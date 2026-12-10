"""Merge supported sheet layout and hyperlinks while preserving relationship IDs."""
from copy import deepcopy
import posixpath
import re
from lxml import etree as ET

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PACKAGE_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
REV_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision'
Q = lambda tag: '{' + NS + '}' + tag
R = lambda tag: '{' + REL_NS + '}' + tag


def reconcile_relationships(books, serialize):
    results = {}
    books[1].link_targets = {}
    for sheet, path in books[1].sheets.items():
        rel_path = posixpath.join(posixpath.dirname(path), '_rels', posixpath.basename(path) + '.rels')
        payloads = [b.parts.get(rel_path) for b in books]
        if payloads[0] == payloads[1] == payloads[2]:
            same = ET.fromstring(payloads[1]) if payloads[1] else []
            books[1].link_targets[sheet] = {r.get('Id'): r.get('Target') for r in same}
            continue
        roots = [ET.fromstring(data) if data else ET.Element('{' + PACKAGE_NS + '}Relationships') for data in payloads]
        def identity(record):
            if record.tag != '{' + PACKAGE_NS + '}Relationship' or set(record.attrib) - {'Id', 'Type', 'Target', 'TargetMode'}:
                raise ValueError(f'{sheet}: unsupported worksheet relationship')
            return tuple(sorted((k, v) for k, v in record.attrib.items() if k != 'Id'))
        def hyperlink(record):
            return record.get('Type', '').endswith('/hyperlink') and record.get('TargetMode') == 'External'
        fixed = [{identity(c) for c in root if not hyperlink(c)} for root in roots]
        if fixed[0] != fixed[1] or fixed[0] != fixed[2]:
            raise ValueError(f'{sheet}: non-hyperlink worksheet relationships changed; manual review required')
        target = deepcopy(roots[1])
        by_key, used = {}, set()
        for c in target:
            if not c.get('Id') or c.get('Id') in used:
                raise ValueError(f'{sheet}: invalid worksheet relationship ID')
            used.add(c.get('Id'))
            by_key.setdefault(identity(c), c.get('Id'))
        for side in (1, 0, 2):
            mapping = {}
            for record in roots[side]:
                original = record.get('Id')
                if not original or original in mapping:
                    raise ValueError(f'{sheet}: invalid worksheet relationship ID')
                key = identity(record)
                if key not in by_key:
                    n = 1
                    while 'rId' + str(n) in used:
                        n += 1
                    new_id = 'rId' + str(n)
                    used.add(new_id)
                    by_key[key] = new_id
                    copied = deepcopy(record)
                    copied.set('Id', new_id)
                    target.append(copied)
                mapping[original] = by_key[key]
            root = ET.fromstring(books[side].parts[path])
            changed = False
            for element in root.iter():
                for name, value in list(element.attrib.items()):
                    if ET.QName(name).namespace != REL_NS:
                        continue
                    if ET.QName(name).localname != 'id' or value not in mapping:
                        raise ValueError(f'{sheet}: unsupported or invalid worksheet relationship reference')
                    if value != mapping[value]:
                        element.set(name, mapping[value])
                        changed = True
            if changed:
                books[side].parts[path] = serialize(root)
        results[rel_path] = serialize(target)
        books[1].link_targets[sheet] = {r.get('Id'): r.get('Target') for r in target}
    return results


def merge_layout(parsed, root, resolver, signature, name):
    nodes = [p[0].find(Q('sheetFormatPr')) for p in parsed]
    signatures = [signature(n) if n is not None else None for n in nodes]
    selected = resolver.choose(*signatures, {'kind': 'sheet_layout', 'sheet': name, 'field': 'Параметры строк'},
                               [dict(n.attrib) if n is not None else None for n in nodes])
    if selected != signatures[2]:
        resolver.style_changes.append({'sheet': name, 'part': '', 'field': 'Параметры строк',
                                       'before': dict(nodes[2].attrib) if nodes[2] is not None else None,
                                       'after': dict(nodes[next(i for i in (1, 2, 0) if signatures[i] == selected)].attrib) if selected is not None else None})
    previous = root.find(Q('sheetFormatPr'))
    if previous is not None:
        root.remove(previous)
    if selected is not None:
        i = next(i for i in (1, 2, 0) if signatures[i] == selected)
        # sheetFormatPr must precede cols and sheetData in the OOXML sequence.
        cols = root.find(Q('cols'))
        anchor = cols if cols is not None else root.find(Q('sheetData'))
        root.insert(list(root).index(anchor), deepcopy(nodes[i]))


def merge_hyperlinks(parsed, root, destinations, resolver, signature, name, targets):
    mappings = []
    for parsed_sheet in parsed:
        source_rows = {record[0]: key for key, record in parsed_sheet[1].items()}
        links = {}
        nodes = parsed_sheet[0].find(Q('hyperlinks'))
        for link in (() if nodes is None else nodes):
            match = re.fullmatch(r'([A-Za-z]+)([1-9][0-9]*)', link.get('ref', ''))
            if link.tag != Q('hyperlink') or not match:
                raise ValueError(f'{name}: hyperlink range is unsupported; manual review required')
            key = source_rows.get(int(match[2]))
            if key is None:
                raise ValueError(f'{name}: hyperlink anchor has no component row; manual review required')
            if key not in destinations:
                continue
            coord = match[1].upper() + str(destinations[key])
            if coord in links:
                raise ValueError(f'{name}: duplicate hyperlink anchor {coord}')
            node = deepcopy(link)
            node.set('ref', coord)
            links[coord] = node
        mappings.append(links)
    previous = root.find(Q('hyperlinks'))
    position = list(root).index(previous) if previous is not None else None
    if previous is not None:
        root.remove(previous)
    hyperlinks = ET.Element(Q('hyperlinks'))
    for coord in sorted(set().union(*mappings)):
        nodes = [m.get(coord) for m in mappings]
        signatures = []
        for n in nodes:
            if n is None:
                signatures.append(None)
                continue
            copied = deepcopy(n)
            copied.attrib.pop('{' + REV_NS + '}uid', None)
            signatures.append(signature(copied))
        selected = resolver.choose(*signatures, {'kind': 'hyperlink', 'sheet': name, 'field': coord},
                                   [{**dict(n.attrib), 'Адрес': targets.get(n.get(R('id')), n.get('location'))} if n is not None else None for n in nodes])
        if selected is not None:
            i = next(i for i in (1, 2, 0) if signatures[i] == selected)
            hyperlinks.append(nodes[i])
    if len(hyperlinks):
        # hyperlink follows conditionalFormatting/dataValidations and precedes print settings.
        if position is None:
            anchors = {Q(t) for t in ('printOptions', 'pageMargins', 'pageSetup', 'headerFooter',
                                     'rowBreaks', 'colBreaks', 'drawing', 'legacyDrawing', 'tableParts', 'extLst')}
            position = next((i for i, c in enumerate(root) if c.tag in anchors), len(root))
        root.insert(position, hyperlinks)


def ignore_calc_features(root):
    extensions = root.find(Q('extLst'))
    if extensions is None:
        return
    calc_ns = 'http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures'
    for ext in list(extensions):
        if ext.tag != Q('ext') or ext.get('uri') != '{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}' or len(ext) != 1:
            continue
        features = ext[0]
        if (features.tag == '{' + calc_ns + '}calcFeatures' and not features.attrib
                and all(c.tag == '{' + calc_ns + '}feature' and set(c.attrib) == {'name'} and not len(c)
                        for c in features)):
            extensions.remove(ext)
    if not len(extensions):
        root.remove(extensions)


def merge_conditional_formatting(parsed, root, destinations, resolver, signature, name):
    groups = [p[0].findall(Q('conditionalFormatting')) for p in parsed]
    signatures = [tuple(signature(n) for n in group) for group in groups]
    display = [{'Правил': sum(len(n) for n in group), 'Области': [n.get('sqref') for n in group]} for group in groups]
    selected = resolver.choose(*signatures, {'kind': 'conditional_format', 'sheet': name,
                                           'field': 'Условное оформление целиком'}, display)
    side = next(i for i in (1, 2, 0) if signatures[i] == selected)
    from openpyxl.utils.cell import range_boundaries
    for node in groups[side]:
        for area in node.get('sqref', '').split():
            try:
                _, first, _, last = range_boundaries(area)
            except ValueError as error:
                raise ValueError(f'{name}: unsupported conditional-format range {area}') from error
            if first is None or last is None:
                raise ValueError(f'{name}: unsupported conditional-format range {area}')
            for key, record in parsed[side][1].items():
                destination = destinations.get(key)
                if destination is not None and destination != record[0] and first <= record[0] <= last:
                    raise ValueError(f'{name}: conditional formatting intersects a relocated row; manual review required')
    existing = root.findall(Q('conditionalFormatting'))
    position = list(root).index(existing[0]) if existing else None
    for node in existing:
        root.remove(node)
    if position is None:
        anchors = {Q(t) for t in ('dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup',
                                 'headerFooter', 'rowBreaks', 'colBreaks', 'drawing', 'legacyDrawing', 'tableParts', 'extLst')}
        position = next((i for i, c in enumerate(root) if c.tag in anchors), len(root))
    for node in groups[side]:
        root.insert(position, deepcopy(node))
        position += 1
    if selected != signatures[2]:
        resolver.style_changes.append({'sheet': name, 'part': '', 'field': 'Условное оформление',
                                       'before': display[2], 'after': display[side]})
