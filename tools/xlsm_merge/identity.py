"""Conservative row identity for literal IDs and pinned formula IDs.

Formula IDs are never evaluated and their cached Excel values are not trusted.
Existing formula rows may merge only while the formula and same-row inputs stay
unchanged. Reordering or changing those inputs requires manual review.
"""
import re
from openpyxl.formula.tokenizer import Tokenizer


class IdentityError(ValueError):
    pass


DETERMINISTIC_FUNCTIONS = {
    'LET', 'IF', 'IFS', 'IFERROR', 'IFNA', 'ISNUMBER', 'ISTEXT', 'ISBLANK',
    'SEARCH', 'FIND', 'SUBSTITUTE', 'REPLACE', 'INT', 'LEFT', 'RIGHT', 'MID',
    'LEN', 'TRIM', 'CLEAN', 'LOWER', 'UPPER', 'CONCATENATE', 'CONCAT', 'TEXT',
    'VALUE', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'ABS', 'MOD', 'AND', 'OR', 'NOT',
}
CELL_REF = re.compile(r'\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$')


def label(cell):
    return f'Формула {cell.coordinate}' if cell.data_type == 'f' else cell.value


def key(sheet, row):
    cell = sheet.cell(row, 1)
    if cell.data_type == 'f':
        formula_signature(sheet, row)
        return ('formula', row)
    return ('part', str(cell.value)) if cell.value is not None else ('unkeyed', row)


def formula_signature(sheet, row):
    visited = {}
    def fail(message):
        raise IdentityError(f'{sheet.title}!A{row}: {message}; manual review required')
    def inspect(coordinate, stack=()):
        coordinate = coordinate.replace('$', '').upper()
        if coordinate in stack or len(stack) >= 32:
            fail('cyclic or excessive formula identity dependencies')
        if coordinate in visited:
            return
        cell = sheet[coordinate]
        if cell.data_type == 'e':
            fail('formula identity depends on an Excel error')
        visited[coordinate] = (cell.data_type, cell.value)
        if cell.data_type != 'f':
            return
        if not isinstance(cell.value, str):
            fail('unsupported array formula identity')
        try:
            tokens = [t for t in Tokenizer(cell.value).items if t.type != 'WHITE-SPACE']
        except Exception as error:
            fail(f'invalid formula identity: {error}')
        # Keep LET bindings scoped to the function that declares them. Workbook
        # names and out-of-scope variables are not safe row-local dependencies.
        frames = []
        for i, token in enumerate(tokens):
            if token.type == 'ARRAY' or (token.type == 'OPERAND' and token.subtype == 'ERROR'):
                fail('unsupported array or error in formula identity')
            if token.subtype == 'OPEN':
                name = token.value[:-1].upper().removeprefix('_XLFN.') if token.type == 'FUNC' else ''
                if token.type == 'FUNC' and name not in DETERMINISTIC_FUNCTIONS:
                    fail(f'unsupported formula identity function {name}')
                frames.append([name, 0, set()])
            elif token.subtype == 'CLOSE':
                if frames:
                    frames.pop()
            elif token.type == 'SEP' and token.subtype == 'ARG' and frames:
                frames[-1][1] += 1
            elif token.type == 'OPERAND' and token.subtype == 'RANGE':
                if (frames and frames[-1][0] == 'LET' and frames[-1][1] % 2 == 0
                        and i + 1 < len(tokens) and tokens[i + 1].type == 'SEP'):
                    frames[-1][2].add(token.value.casefold())
                    continue
                match = CELL_REF.fullmatch(token.value)
                if match:
                    if int(match[2]) != row:
                        fail('formula identity references another row')
                    inspect(token.value, (*stack, coordinate))
                elif not any(token.value.casefold() in frame[2] for frame in frames):
                    fail(f'unsupported formula identity reference {token.value!r}')
    inspect(f'A{row}')
    return tuple(sorted(visited.items()))


def guard_formula_rows(sheets):
    """Existing formula rows cannot change identity, inputs or physical slot."""
    base, *others = sheets
    for (cell,) in base.iter_rows(min_row=2, max_col=1):
        if cell.data_type != 'f':
            continue
        signature = formula_signature(base, cell.row)
        for sheet in others:
            candidate = sheet.cell(cell.row, 1)
            if candidate.value is None and not any(c.value is not None for c in sheet[cell.row]):
                continue  # deletion is resolved by the normal three-way rules
            if candidate.data_type != 'f' or formula_signature(sheet, cell.row) != signature:
                raise IdentityError(f'{base.title}!{cell.coordinate}: formula identity or its inputs changed, '
                                    'or the row moved; manual review required')
