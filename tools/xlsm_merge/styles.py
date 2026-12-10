"""Merge OOXML style pools by content, remapping every supported index."""
from copy import deepcopy
from lxml import etree as ET

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
Q = lambda tag: '{' + NS + '}' + tag
ORDER = ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs',
         'cellStyles', 'dxfs', 'tableStyles', 'colors', 'extLst']
DXF_ATTRS = {'dxfId', 'headerRowDxfId', 'dataDxfId', 'totalsRowDxfId',
             'headerRowBorderDxfId', 'tableBorderDxfId', 'totalsRowBorderDxfId'}


def reconcile(books, signature, serialize, resolver):
    roots = [ET.fromstring(b.parts['xl/styles.xml']) for b in books]
    result = deepcopy(roots[1])
    maps = [{} for _ in books]
    handled = set()
    def install(name, table):
        previous = result.find(Q(name))
        if previous is not None:
            result.replace(previous, table)
        else:
            position = next((i for i, c in enumerate(result)
                             if ET.QName(c).localname in ORDER and ORDER.index(ET.QName(c).localname) > ORDER.index(name)), len(result))
            result.insert(position, table)
    def section(name, child, transform=lambda record, side: record):
        handled.add(Q(name))
        tables = [r.find(Q(name)) for r in roots]
        if all(t is None for t in tables):
            for m in maps:
                m[name] = {}
            return
        attrs = [{k: v for k, v in t.attrib.items() if k != 'count'} if t is not None else {} for t in tables]
        if attrs[0] != attrs[1] or attrs[0] != attrs[2]:
            raise ValueError(f'{name}: unsupported style-table metadata change')
        records = []
        for side, table in enumerate(tables):
            converted = []
            for record in (() if table is None else table):
                if record.tag != Q(child):
                    raise ValueError(f'{name}: unsupported style record {record.tag}')
                converted.append(transform(deepcopy(record), side))
            records.append(converted)
        target = deepcopy(tables[1]) if tables[1] is not None else ET.Element(Q(name))
        for c in list(target):
            target.remove(c)
        target.extend(records[1])
        indices = {signature(c): i for i, c in enumerate(target)}
        for side in (1, 0, 2):
            mapping = {}
            for i, record in enumerate(records[side]):
                key = signature(record)
                if key not in indices:
                    indices[key] = len(target)
                    target.append(record)
                mapping[i] = indices[key]
            maps[side][name] = mapping
        target.set('count', str(len(target)))
        install(name, target)
    # Custom number formats use explicit IDs, unlike the zero-based pools.
    handled.add(Q('numFmts'))
    formats = []
    for root in roots:
        table = root.find(Q('numFmts'))
        current = {}
        for record in (() if table is None else table):
            if record.tag != Q('numFmt') or set(record.attrib) != {'numFmtId', 'formatCode'}:
                raise ValueError('Unsupported custom number format')
            number = int(record.get('numFmtId'))
            if number < 164 or number in current:
                raise ValueError('Invalid custom number format ID')
            current[number] = record.get('formatCode')
        formats.append(current)
    target_formats = deepcopy(roots[1].find(Q('numFmts')))
    if target_formats is None:
        target_formats = ET.Element(Q('numFmts'))
    used = set(formats[1])
    by_code = {c.get('formatCode'): int(c.get('numFmtId')) for c in target_formats}
    def register_format(code):
        if code not in by_code:
            number = 164
            while number in used:
                number += 1
            used.add(number)
            by_code[code] = number
            ET.SubElement(target_formats, Q('numFmt'), numFmtId=str(number), formatCode=code)
        return by_code[code]
    for side in (1, 0, 2):
        maps[side]['numFmts'] = {n: register_format(code) for n, code in formats[side].items()}
        # Differential formats may define an inline custom number format.
        for element in roots[side].iter(Q('numFmt')):
            if int(element.get('numFmtId')) >= 164:
                register_format(element.get('formatCode'))
    if len(target_formats) or any(r.find(Q('numFmts')) is not None for r in roots):
        target_formats.set('count', str(len(target_formats)))
        install('numFmts', target_formats)
    def translate(side, pool, number):
        try:
            number = int(number)
            if pool == 'numFmts' and 0 <= number < 164:
                return number
            return maps[side][pool][number]
        except (ValueError, KeyError) as error:
            raise ValueError(f'Invalid {pool} style index: {number}') from error
    for name, tag in [('fonts', 'font'), ('fills', 'fill'), ('borders', 'border')]:
        section(name, tag)
    def xf(record, side, inherited=False):
        for attr, pool in [('fontId', 'fonts'), ('fillId', 'fills'), ('borderId', 'borders'), ('numFmtId', 'numFmts')]:
            number = str(translate(side, pool, record.get(attr, '0')))
            if attr in record.attrib or number != '0':
                record.set(attr, number)
        if inherited:
            number = str(translate(side, 'cellStyleXfs', record.get('xfId', '0')))
            if 'xfId' in record.attrib or number != '0':
                record.set('xfId', number)
        elif 'xfId' in record.attrib:
            raise ValueError('Unsupported inheritance in cellStyleXfs')
        return record
    section('cellStyleXfs', 'xf', xf)
    section('cellXfs', 'xf', lambda record, side: xf(record, side, True))
    def differential(record, side):
        for child in record.iter(Q('numFmt')):
            number = int(child.get('numFmtId'))
            child.set('numFmtId', str(register_format(child.get('formatCode')) if number >= 164 else number))
        return record
    section('dxfs', 'dxf', differential)
    def dxf_refs(root, side, path):
        changed = False
        for element in root.iter():
            for name, value in list(element.attrib.items()):
                local = ET.QName(name).localname
                if not local.lower().endswith('dxfid'):
                    continue
                if (local not in DXF_ATTRS or ET.QName(name).namespace is not None
                        or ET.QName(element).namespace != NS):
                    raise ValueError(f'{path}: unsupported differential-style reference {name}')
                updated = str(translate(side, 'dxfs', value))
                if updated != value:
                    element.set(name, updated)
                    changed = True
        return changed
    # Normalize references before comparing named style metadata or package XML.
    for side, (root, book) in enumerate(zip(roots, books)):
        for style in root.findall(Q('cellStyles') + '/' + Q('cellStyle')):
            style.set('xfId', str(translate(side, 'cellStyleXfs', style.get('xfId'))))
        dxf_refs(root, side, 'xl/styles.xml')
        for path, data in list(book.parts.items()):
            if path == 'xl/styles.xml' or not path.endswith('.xml'):
                continue
            other = ET.fromstring(data)
            if dxf_refs(other, side, path):
                book.parts[path] = serialize(other)
    # Named definitions can be added independently. A real clash is user-selectable.
    for name, child in [('cellStyles', 'cellStyle'), ('tableStyles', 'tableStyle')]:
        handled.add(Q(name))
        tables = [r.find(Q(name)) for r in roots]
        if all(t is None for t in tables):
            continue
        attrs = [{k: v for k, v in t.attrib.items() if k != 'count'} if t is not None else {} for t in tables]
        attr_keys = set().union(*attrs)
        table = ET.Element(Q(name))
        for attr in sorted(attr_keys):
            values = [a.get(attr) for a in attrs]
            selected = resolver.choose(*values, {'kind': 'style_definition', 'part': name, 'field': attr})
            if selected is not None:
                table.set(attr, selected)
        records = []
        for original in tables:
            mapping = {}
            for record in (() if original is None else original):
                key = record.get('name')
                if record.tag != Q(child) or key is None or key in mapping:
                    raise ValueError(f'{name}: unsupported or duplicate named style')
                mapping[key] = record
            records.append(mapping)
        order = list(records[1]) + sorted((set(records[0]) | set(records[2])) - set(records[1]))
        for key in order:
            nodes = [r.get(key) for r in records]
            keys = [signature(n) if n is not None else None for n in nodes]
            selected = resolver.choose(*keys, {'kind': 'style_definition', 'part': key, 'field': name},
                                       [ET.tostring(n).decode() if n is not None else None for n in nodes])
            if selected is not None:
                index = next(i for i in (1, 2, 0) if keys[i] == selected)
                table.append(deepcopy(nodes[index]))
        table.set('count', str(len(table)))
        install(name, table)
    # Extensions/colors with unknown indexing stay conservative.
    other = [tuple(signature(c) for c in r if c.tag not in handled) for r in roots]
    if other[0] != other[1] or other[0] != other[2]:
        raise ValueError('Unsupported style extension or indexed-colour change; manual review required')
    for side, book in enumerate(books):
        book.style_map = maps[side]['cellXfs']
    from openpyxl.styles.numbers import BUILTIN_FORMATS
    details = {}
    for i, record in enumerate(result.find(Q('cellXfs'))):
        font = result.find(Q('fonts'))[int(record.get('fontId', '0'))]
        fill = result.find(Q('fills'))[int(record.get('fillId', '0'))]
        def prop(tag):
            child = font.find(Q(tag))
            return child.get('val', '1') if child is not None else None
        number = int(record.get('numFmtId', '0'))
        details[i] = {'Шрифт': prop('name'), 'Размер': prop('sz'), 'Жирный': prop('b'),
                      'Курсив': prop('i'), 'Формат числа': BUILTIN_FORMATS.get(number) or next((code for code, n in by_code.items() if n == number), str(number)),
                      'Заливка': serialize(fill).decode(),
                      'Границы': serialize(result.find(Q('borders'))[int(record.get('borderId', '0'))]).decode()}
    for book in books:
        book.style_details = details
    raw = books[1].parts['xl/styles.xml']
    # Preserve the original style XML on an exact roundtrip.
    original_roots = [ET.fromstring(b.parts['xl/styles.xml']) for b in books]
    return raw if all(signature(r) == signature(result) for r in original_roots) else serialize(result)
