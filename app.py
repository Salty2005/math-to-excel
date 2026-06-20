import re
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext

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


def translate_math_to_excel(expression: str) -> str:
    expr = expression.strip()

    if expr.lower().startswith('excel:') or expr.startswith('='):
        return expr if expr.startswith('=') else '=' + expr[6:].strip()

    expr = re.sub(r'(\d+)\s*(st|nd|rd|th)\b', r'\1', expr, flags=re.IGNORECASE)
    expr = re.sub(r'(\d+)\s*%\s+of\s+', r'(\1/100)*', expr, flags=re.IGNORECASE)
    expr = re.sub(r'(\d+)\s*%', r'(\1/100)', expr, flags=re.IGNORECASE)

    m = re.match(r'if\s+(.+?)\s+then\s+(.+?)\s+else\s+(.+)', expr, re.IGNORECASE)
    if m:
        cond = _ops(m.group(1).strip())
        tv = _ops(m.group(2).strip())
        fv = _ops(m.group(3).strip())
        return f'=IF({cond},{tv},{fv})'

    m = re.match(r'(?:square\s+root\s+of|sqrt\s+of)\s+(.+)', expr, re.IGNORECASE)
    if m:
        return f'=SQRT({m.group(1).strip()})'

    m = re.match(r'square\s+of\s+(.+)', expr, re.IGNORECASE)
    if m:
        return f'={m.group(1).strip()}^2'

    m = re.match(r'cube\s+of\s+(.+)', expr, re.IGNORECASE)
    if m:
        return f'={m.group(1).strip()}^3'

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

    for word, xl in sorted(FUNCTIONS.items(), key=lambda x: -len(x[0])):
        expr = re.sub(r'\b' + re.escape(word) + r'\s*\(', xl + '(', expr, flags=re.IGNORECASE)

    expr = re.sub(r'(?<![a-zA-Z])x(?![a-zA-Z])', '*', expr, flags=re.IGNORECASE)
    expr = expr.replace('÷', '/').replace('×', '*').replace('·', '*')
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


EXAMPLES = [
    ("2 + 3 * 4", "=2+3*4"),
    ("sum(A1:A10)", "=SUM(A1:A10)"),
    ("average(B1:B5)", "=AVERAGE(B1:B5)"),
    ("square root of 16", "=SQRT(16)"),
    ("A1 raised to the 3", "=A1^3"),
    ("round(3.14159, 2)", "=ROUND(3.14159,2)"),
    ("abs(-5)", "=ABS(-5)"),
    ("max(A1,A2,A3)", "=MAX(A1,A2,A3)"),
    ("25% of 80", "=(25/100)*80"),
    ("if A1 > 5 then A2 else A3", "=IF(A1>5,A2,A3)"),
    ("square of 5", "=5^2"),
    ("A1 times B1 plus C1", "=A1*B1+C1"),
    ("A1 x B1", "=A1*B1"),
    ("concatenate(A1, B1)", "=CONCATENATE(A1,B1)"),
]


class MathToExcelApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Math to Excel Formula Converter")
        self.root.geometry("650x580")
        self.root.resizable(False, False)
        self.root.configure(bg="#1e1e2e")

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TLabel", background="#1e1e2e", foreground="#cdd6f4", font=("Segoe UI", 12))
        style.configure("Title.TLabel", background="#1e1e2e", foreground="#89b4fa", font=("Segoe UI", 18, "bold"))
        style.configure("Convert.TButton", background="#a6e3a1", foreground="#1e1e2e", font=("Segoe UI", 12, "bold"), padding=(20, 8))
        style.configure("Copy.TButton", background="#89b4fa", foreground="#1e1e2e", font=("Segoe UI", 10), padding=(10, 4))
        style.configure("Clear.TButton", background="#f38ba8", foreground="#1e1e2e", font=("Segoe UI", 10), padding=(10, 4))
        style.configure("History.TButton", background="#6c7086", foreground="#cdd6f4", font=("Segoe UI", 9), padding=(6, 2))

        main = ttk.Frame(root, padding=20)
        main.pack(fill="both", expand=True)

        ttk.Label(main, text="Math to Excel Converter", style="Title.TLabel").pack(pady=(0, 16))

        ttk.Label(main, text="Enter a math expression:").pack(anchor="w")
        self.input_entry = tk.Entry(main, font=("Consolas", 13), bg="#313244", fg="#cdd6f4",
                                     insertbackground="#cdd6f4", relief="flat", bd=8)
        self.input_entry.pack(fill="x", pady=(4, 8))
        self.input_entry.bind("<Return>", lambda e: self.convert())
        self.input_entry.focus()

        btn_frame = ttk.Frame(main)
        btn_frame.pack(fill="x", pady=(0, 12))
        ttk.Button(btn_frame, text="Convert", style="Convert.TButton", command=self.convert).pack(side="left", padx=(0, 8))
        ttk.Button(btn_frame, text="Copy", style="Copy.TButton", command=self.copy_result).pack(side="left", padx=(0, 8))
        ttk.Button(btn_frame, text="Clear", style="Clear.TButton", command=self.clear).pack(side="left")

        ttk.Label(main, text="Excel Formula:").pack(anchor="w")
        self.result_var = tk.StringVar(value="")
        self.result_entry = tk.Entry(main, font=("Consolas", 13), bg="#313244", fg="#a6e3a1",
                                      insertbackground="#a6e3a1", relief="flat", bd=8,
                                      textvariable=self.result_var, state="readonly")
        self.result_entry.pack(fill="x", pady=(4, 12))

        hist_frame = ttk.Frame(main)
        hist_frame.pack(fill="both", expand=True)
        ttk.Label(hist_frame, text="History:", font=("Segoe UI", 10, "bold"), background="#1e1e2e", foreground="#6c7086").pack(anchor="w")
        self.history = scrolledtext.ScrolledText(hist_frame, height=8, font=("Consolas", 10),
                                                  bg="#181825", fg="#a6adc8", insertbackground="#a6adc8",
                                                  relief="flat", bd=6, state="disabled", wrap="word")
        self.history.pack(fill="both", expand=True, pady=(4, 0))

        ttk.Button(hist_frame, text="Clear History", style="History.TButton", command=self.clear_history).pack(anchor="e", pady=(4, 0))

        self.history_entries = []

    def convert(self):
        expr = self.input_entry.get().strip()
        if not expr:
            return
        result = translate_math_to_excel(expr)
        self.result_var.set(result)
        self.history.configure(state="normal")
        self.history.insert("end", f"  {expr}\n→ {result}\n\n")
        self.history.see("end")
        self.history.configure(state="disabled")
        self.history_entries.append((expr, result))

    def copy_result(self):
        result = self.result_var.get()
        if result:
            self.root.clipboard_clear()
            self.root.clipboard_append(result)
            messagebox.showinfo("Copied", f"Copied to clipboard:\n{result}")

    def clear(self):
        self.input_entry.delete(0, "end")
        self.result_var.set("")
        self.input_entry.focus()

    def clear_history(self):
        self.history.configure(state="normal")
        self.history.delete("1.0", "end")
        self.history.configure(state="disabled")
        self.history_entries.clear()


def main():
    root = tk.Tk()
    MathToExcelApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()
