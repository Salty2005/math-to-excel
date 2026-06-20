import re

FUNCTIONS = {
    'sum': 'SUM', 'average': 'AVERAGE', 'avg': 'AVERAGE', 'mean': 'AVERAGE',
    'min': 'MIN', 'max': 'MAX', 'count': 'COUNT', 'counta': 'COUNTA',
    'abs': 'ABS', 'sqrt': 'SQRT', 'power': 'POWER',
    'round': 'ROUND', 'rounddown': 'ROUNDDOWN', 'roundup': 'ROUNDUP',
    'floor': 'FLOOR', 'ceiling': 'CEILING', 'int': 'INT', 'mod': 'MOD',
    'sin': 'SIN', 'cos': 'COS', 'tan': 'TAN',
    'asin': 'ASIN', 'acos': 'ACOS', 'atan': 'ATAN',
    'log': 'LOG', 'log10': 'LOG10', 'ln': 'LN', 'exp': 'EXP',
    'pi': 'PI', 'now': 'NOW', 'today': 'TODAY',
    'len': 'LEN', 'left': 'LEFT', 'right': 'RIGHT', 'mid': 'MID',
    'upper': 'UPPER', 'lower': 'LOWER', 'trim': 'TRIM',
    'concatenate': 'CONCATENATE', 'concat': 'CONCATENATE',
    'if': 'IF', 'and': 'AND', 'or': 'OR', 'not': 'NOT',
    'true': 'TRUE', 'false': 'FALSE',
    'vlookup': 'VLOOKUP', 'hlookup': 'HLOOKUP',
    'index': 'INDEX', 'match': 'MATCH', 'rank': 'RANK',
    'npv': 'NPV', 'irr': 'IRR', 'pmt': 'PMT', 'pv': 'PV', 'fv': 'FV',
    'nper': 'NPER', 'rand': 'RAND', 'randbetween': 'RANDBETWEEN',
    'choose': 'CHOOSE', 'indirect': 'INDIRECT', 'offset': 'OFFSET',
    'text': 'TEXT', 'value': 'VALUE',
    'date': 'DATE', 'year': 'YEAR', 'month': 'MONTH', 'day': 'DAY',
    'hour': 'HOUR', 'minute': 'MINUTE', 'second': 'SECOND',
}

CELL = r'[A-Za-z]{1,3}\d{1,7}'
CELL_RANGE = CELL + r':' + CELL


def translate_math_to_excel(expression: str) -> str:
    expr = expression.strip()

    if expr.lower().startswith('excel:') or expr.startswith('='):
        return expr if expr.startswith('=') else '=' + expr[6:].strip()

    # Ordinals: 1st, 2nd, 3rd, 4th
    expr = re.sub(r'(\d+)\s*(st|nd|rd|th)\b', r'\1', expr, flags=re.IGNORECASE)

    # Percent: "25% of 80" => =(25/100)*80
    expr = re.sub(r'(\d+)\s*%\s+of\s+', r'(\1/100)*', expr, flags=re.IGNORECASE)
    # Percent: "25% of 80" but also standalone "25%" => =(25/100)
    expr = re.sub(r'(\d+)\s*%', r'(\1/100)', expr, flags=re.IGNORECASE)

    # IF/THEN/ELSE
    m = re.match(r'if\s+(.+?)\s+then\s+(.+?)\s+else\s+(.+)', expr, re.IGNORECASE)
    if m:
        cond = _ops(m.group(1).strip())
        tv = _ops(m.group(2).strip())
        fv = _ops(m.group(3).strip())
        return f'=IF({cond},{tv},{fv})'

    # Square root: capture what follows
    m = re.match(r'(?:square\s+root\s+of|sqrt\s+of)\s+(.+)', expr, re.IGNORECASE)
    if m:
        return f'=SQRT({m.group(1).strip()})'

    # Square of X => X^2
    m = re.match(r'square\s+of\s+(.+)', expr, re.IGNORECASE)
    if m:
        val = m.group(1).strip()
        return f'={val}^2'

    # Cube of X => X^3
    m = re.match(r'cube\s+of\s+(.+)', expr, re.IGNORECASE)
    if m:
        val = m.group(1).strip()
        return f'={val}^3'

    # Phrase replacements
    replacements = [
        (r'square\s+root\s+of\s+', 'SQRT('),
        (r'square\s+root\s+', 'SQRT('),
        (r'root\s+of\s+', 'SQRT('),
        (r'raised?\s+to\s+(?:the\s+)?(?:power\s+of\s+)?', '^'),
        (r'raise\s+', '^'),
        (r'to\s+the\s+power\s+of\s+', '^'),
        (r'to\s+the\s+', '^'),
        (r'times\s+', '*'),
        (r'multiplied?\s+by\s+', '*'),
        (r'divided?\s+by\s+', '/'),
        (r'plus\s+', '+'),
        (r'minus\s+', '-'),
        (r'greater\s+than\s+or\s+equal\s+to\s+', '>='),
        (r'less\s+than\s+or\s+equal\s+to\s+', '<='),
        (r'not\s+equal\s+to\s+', '<>'),
        (r'greater\s+than\s+', '>'),
        (r'less\s+than\s+', '<'),
        (r'equal\s+to\s+', '='),
    ]
    for pat, repl in replacements:
        expr = re.sub(pat, repl, expr, flags=re.IGNORECASE)

    # Convert function names: sum( -> SUM(
    for word, xl in sorted(FUNCTIONS.items(), key=lambda x: -len(x[0])):
        expr = re.sub(r'\b' + re.escape(word) + r'\s*\(', xl + '(', expr, flags=re.IGNORECASE)

    # Handle x as multiplication (not inside words like max, text)
    expr = re.sub(r'(?<![a-zA-Z])x(?![a-zA-Z])', '*', expr, flags=re.IGNORECASE)

    # Handle special unicode operators
    expr = expr.replace('÷', '/').replace('×', '*').replace('·', '*')

    # Clean spaces
    expr = re.sub(r'\s+', '', expr)

    if not expr.startswith('='):
        expr = '=' + expr

    return expr


def _ops(expr: str) -> str:
    expr = re.sub(r'\s+', '', expr)
    expr = re.sub(r'(?<![a-zA-Z])x(?![a-zA-Z])', '*', expr, flags=re.IGNORECASE)
    expr = expr.replace('÷', '/').replace('×', '*').replace('·', '*')
    for word, xl in sorted(FUNCTIONS.items(), key=lambda x: -len(x[0])):
        expr = re.sub(r'\b' + re.escape(word) + r'\s*\(', xl + '(', expr, flags=re.IGNORECASE)
    return expr


def main():
    print("=" * 50)
    print("  MATH TO EXCEL FORMULA CONVERTER")
    print("=" * 50)
    print()
    print("Type a math expression and press Enter.")
    print("Type 'quit' or 'exit' to stop.")
    print()
    print("Examples:")
    print("  2 + 3 * 4             =>  =2+3*4")
    print("  sum(A1:A10)           =>  =SUM(A1:A10)")
    print("  average(B1:B5)        =>  =AVERAGE(B1:B5)")
    print("  square root of 16     =>  =SQRT(16)")
    print("  A1 raised to the 3    =>  =A1^3")
    print("  round(3.14159, 2)     =>  =ROUND(3.14159,2)")
    print("  abs(-5)               =>  =ABS(-5)")
    print("  max(A1,A2,A3)         =>  =MAX(A1,A2,A3)")
    print("  25% of 80             =>  =(25/100)*80")
    print("  if A1>5 then A2 else A3")
    print("                         =>  =IF(A1>5,A2,A3)")
    print("  square of 5           =>  =5^2")
    print("  A1 times B1 plus C1   =>  =A1*B1+C1")
    print()

    while True:
        try:
            expr = input("Math> ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\nGoodbye!")
            break
        if not expr:
            continue
        if expr.lower() in ('quit', 'exit', 'q'):
            print("Goodbye!")
            break
        print(f"  Excel: {translate_math_to_excel(expr)}")
        print()


if __name__ == '__main__':
    main()
