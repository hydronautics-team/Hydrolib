"""Translate A1 references through component identities, never Excel caches."""
import re
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils.cell import column_index_from_string
from identity import key as identity_key

CELL = re.compile(r'(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]{0,6})$')


class ReferenceError(ValueError):
    pass


class References:
    def __init__(self, workbook):
        self.workbook = workbook
        self.sheets = {s.casefold(): s for s in workbook.sheetnames}
        self.rows = {}
        for sheet in workbook:
            rows = {1: ('fixed', 1)}
            seen = set()
            for row in sheet.iter_rows(min_row=2):
                if not any(c.value is not None for c in row):
                    continue
                key = identity_key(sheet, row[0].row)
                if key in seen:
                    raise ReferenceError(f'{sheet.title}: duplicate Part Number {key[1]!r}')
                seen.add(key)
                rows[row[0].row] = key
            self.rows[sheet.title] = rows

    def parse(self, token, current):
        prefix = ''
        if '!' in token:
            text, token = token.rsplit('!', 1)
            title = text[1:-1].replace("''", "'") if text.startswith("'") and text.endswith("'") else text
            if title.casefold() not in self.sheets:
                raise ReferenceError('external or unknown-sheet reference: ' + text)
            current = self.sheets[title.casefold()]
            prefix = text + '!'
        if re.fullmatch(r'\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}', token):
            return ('columns', current, prefix, token)
        pieces = token.split(':')
        matches = [CELL.fullmatch(p) for p in pieces]
        if len(pieces) not in (1, 2) or not all(matches):
            raise ReferenceError('unsupported named, structured or dynamic reference: ' + token)
        for match in matches:
            if column_index_from_string(match[2]) > 16384 or int(match[4]) > 1048576:
                raise ReferenceError('reference outside Excel bounds: ' + token)
        first, last = int(matches[0][4]), int(matches[-1][4])
        if last < first or last - first > 10000:
            raise ReferenceError('reversed or excessively large range: ' + token)
        keys = tuple(self.rows[current].get(r, ('blank', r)) for r in range(first, last + 1))
        return ('cells', current, prefix, matches, keys)

    def tokens(self, value):
        tokens = [t for t in Tokenizer(value).items]
        frames = []
        for i, t in enumerate(tokens):
            if t.subtype == 'OPEN':
                frames.append([t.value[:-1].upper().removeprefix('_XLFN.') if t.type == 'FUNC' else '', 0, set()])
            elif t.subtype == 'CLOSE':
                if frames:
                    frames.pop()
            elif t.type == 'SEP' and t.subtype == 'ARG' and frames:
                frames[-1][1] += 1
            local = False
            if t.type == 'OPERAND' and t.subtype == 'RANGE':
                following = next((x for x in tokens[i+1:] if x.type != 'WHITE-SPACE'), None)
                if (frames and frames[-1][0] == 'LET' and frames[-1][1] % 2 == 0
                        and following is not None and following.type == 'SEP'):
                    frames[-1][2].add(t.value.casefold())
                    local = True
                elif any(t.value.casefold() in frame[2] for frame in frames):
                    local = True
                elif ('[@' in t.value or '[#This Row]' in t.value) and '!' not in t.value:
                    local = True
            yield t, local

    def canonical(self, value, sheet):
        result = []
        for token, local in self.tokens(value):
            if token.type == 'WHITE-SPACE':
                continue
            if token.type == 'OPERAND' and token.subtype == 'RANGE' and not local:
                try:
                    ref = self.parse(token.value, sheet)
                    if ref[0] == 'columns':
                        result.append(('columns', ref[1], ref[3].upper()))
                    else:
                        result.append(('cells', ref[1], tuple((m[1], m[2].upper(), m[3]) for m in ref[3]), ref[4]))
                except ReferenceError:
                    # Compare opaque expressions literally. Rewriting them is
                    # forbidden if any component was relocated or deleted.
                    result.append(('opaque', token.value))
            else:
                result.append((token.type, token.subtype, token.value))
        return tuple(result)

    def changed(self, destinations):
        return any(destinations.get(s, {}).get(k) != row for s, rows in self.rows.items() for row, k in rows.items())

    def rewrite(self, value, sheet, destinations, moved=False):
        result = []
        tokens = list(self.tokens(value))
        for token, local in tokens:
            if moved and token.type == 'FUNC' and token.subtype == 'OPEN' and token.value[:-1].upper().removeprefix('_XLFN.') in {'INDIRECT', 'OFFSET'}:
                raise ReferenceError('dynamic INDIRECT/OFFSET references require manual review after row moves')
            if moved and token.type == 'OPERAND' and token.subtype == 'ERROR' and token.value == '#REF!':
                raise ReferenceError('formula contains a broken #REF! reference')
            if token.type != 'OPERAND' or token.subtype != 'RANGE' or local:
                result.append(token.value)
                continue
            try:
                ref = self.parse(token.value, sheet)
            except ReferenceError:
                if moved:
                    raise
                result.append(token.value)
                continue
            if ref[0] == 'columns':
                result.append(token.value)
                continue
            _, title, prefix, matches, keys = ref
            mapping = destinations.get(title, {})
            occupied = {row for key, row in mapping.items() if key[0] != 'fixed'}
            output = []
            for key in keys:
                if key[0] == 'blank':
                    if key[1] in occupied:
                        raise ReferenceError(f'{title}!{key[1]}: blank referenced row is occupied by a different component')
                    output.append(key[1])
                elif key not in mapping:
                    raise ReferenceError(f'{title}/{key[1]}: formula references a deleted component')
                else:
                    output.append(mapping[key])
            if output != list(range(output[0], output[0]+len(output))):
                raise ReferenceError(f'{title}: formula range became non-contiguous or reordered; manual review required')
            addresses = [m[1]+m[2]+m[3]+str(output[0 if i == 0 else -1]) for i, m in enumerate(matches)]
            result.append(prefix+':'.join(addresses))
        if result == [t.value for t, _ in tokens]:
            return value
        # Tokenizer canonicalizes whitespace. Preserve the exact source layout,
        # particularly multiline LET expressions used as pinned identities.
        chunks, cursor = ['='], 1
        for (token, _), replacement in zip(tokens, result):
            if token.type == 'WHITE-SPACE':
                end = cursor
                while end < len(value) and value[end].isspace():
                    end += 1
                chunks.append(value[cursor:end])
                cursor = end
            else:
                if not value.startswith(token.value, cursor):
                    raise ReferenceError('cannot locate formula token safely')
                chunks.append(replacement)
                cursor += len(token.value)
        chunks.append(value[cursor:])
        return ''.join(chunks)
