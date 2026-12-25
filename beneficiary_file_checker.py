import csv
import io
import math
import random
import tempfile
import time
import wave
import re
import tkinter as tk
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

INK, SIDE, PAGE, CARD, MUTED = "#14213D", "#5B2A86", "#FFF7E6", "#FFFFFF", "#3F4A5F"
ISSUE_COLORS = {
    "Blank field": "#475569",
    "Duplicate registration number": "#C2410C",
    "Invalid registration number": "#BE123C",
    "Extra spaces in name": "#2563EB",
    "KYC note in name": "#0F766E",
    "Possible typo / joined text": "#7C3AED",
}
KYC_TERMS = ["KYC TO BE", "KYC REQ", "KYC REQUIRED", "NON KYC", "NKYC", "KYC DUE",
             "KYC COMPLIED", "OBTAIN KYC", "UPDATE KYC", "KYC PENDING", "KYC OBTAIN"]
KYC_RE = re.compile("|".join(sorted(KYC_TERMS, key=len, reverse=True)))


def sheet_names(path):
    from openpyxl import load_workbook
    book = load_workbook(path, read_only=True)
    names = book.sheetnames
    book.close()
    return names


def read_table(path, sheet=None):
    if Path(path).suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        book = load_workbook(path, read_only=True, data_only=True)
        ws = book[sheet] if sheet else book.worksheets[0]
        rows = [["" if v is None else str(v) for v in r] for r in ws.iter_rows(values_only=True)]
        book.close()
        return tidy(rows, "Excel sheet")
    raw = Path(path).read_bytes()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        text = raw.decode("utf-16")
    else:
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("cp1252", errors="replace")
    first = next((line for line in text.splitlines() if line.strip()), "")
    delimiter = max("\t|;,", key=first.count)
    rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delimiter))
    return tidy(rows, delimiter)


def tidy(rows, delimiter):
    rows = [r for r in rows if any(v.strip() for v in r)]
    if not rows:
        raise ValueError("The selected file is empty.")
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]
    headers = [v.strip() or f"Column {i + 1}" for i, v in enumerate(rows[0])]
    return headers, rows[1:], delimiter


def find_column(headers, candidates, fallback):
    for candidate in candidates:
        for i, name in enumerate(headers):
            if candidate in name.lower():
                return i
    return min(fallback, len(headers) - 1)


def clean_name(name):
    name = " ".join(name.split())
    bare = KYC_RE.sub("", name.upper())
    if bare == name.upper():
        return name
    cut = re.sub(KYC_RE.pattern, "", name, flags=re.I)
    cut = re.sub(r"\(\s*\)|\[\s*\]", "", cut)
    return " ".join(cut.split()).strip(" -/,;:*")


def save_csv(path, headers, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as file:
        writer = csv.writer(file)
        for row in [headers, *rows]:
            writer.writerow(["'" + v if str(v).startswith(("=", "+", "@")) else v for v in row])


def analyse_file(path, sheet=None):
    headers, rows, delimiter = read_table(path, sheet)
    reg_col = find_column(headers, ["reg no", "registration", "reg. no"], 0)
    entity_col = find_column(headers, ["entities", "entity", "category"], 1)
    name_col = find_column(headers, ["beneficiary name", "name"], 2)
    found = {kind: [] for kind in ISSUE_COLORS}
    registrations = defaultdict(list)
    entities, kyc, review, kyc_column = Counter(), Counter(), [], []

    for number, row in enumerate(rows, 2):
        reg, entity, name = row[reg_col].strip(), row[entity_col].strip(), row[name_col]
        terms = list(dict.fromkeys(KYC_RE.findall(" ".join(name.upper().split()))))
        reasons = []
        for col, value in enumerate(row):
            if not value.strip():
                found["Blank field"].append((number, headers[col], "Blank field"))
        if reg:
            registrations[reg.upper()].append(number)
            if not re.fullmatch(r"[A-Z]{2}\d{9}", reg):
                found["Invalid registration number"].append((number, reg, "Expected format like AA123456789"))
        if entity:
            entities[entity] += 1
        if re.search(r"\s{2,}", name):
            reasons.append("Multiple consecutive spaces")
            found["Extra spaces in name"].append((number, name, reasons[-1]))
        if terms:
            kyc.update(terms)
            reasons.append("KYC note: " + ", ".join(terms))
            found["KYC note in name"].append((number, name, reasons[-1]))
        if re.search(r"BRNACH|KYCTOBE|KYC KYC", name.upper()):
            reasons.append("Possible typo or joined text")
            found["Possible typo / joined text"].append((number, name, reasons[-1]))
        if reasons:
            review.append((number, reg, entity, name, "; ".join(reasons)))
        kyc_column.append(", ".join(terms))

    for value, places in registrations.items():
        if len(places) > 1:
            found["Duplicate registration number"].append(
                (", ".join(map(str, places)), value, f"Appears {len(places)} times"))

    issues = [(kind, str(a), b, c) for kind, items in found.items() for a, b, c in items]
    summary = {
        "File name": Path(path).name,
        "Total records": len(rows),
        "Total columns": len(headers),
        "Issue entries": len(issues),
        "Entity categories": len(entities),
        "Detected delimiter": "TAB" if delimiter == "\t" else delimiter,
        "Registration number field": headers[reg_col],
        "Entity field": headers[entity_col],
        "Beneficiary name field": headers[name_col],
    }
    summary.update({f"{kind} (count)": len(items) for kind, items in found.items()})
    return dict(columns=(reg_col, entity_col, name_col), summary=summary, entities=entities, kyc=kyc, issues=issues, review=review,
                headers=headers, rows=rows, kyc_column=kyc_column)


def export_excel(path, result):
    try:
        from openpyxl import Workbook
        from openpyxl.chart import BarChart, Reference
        from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
        from openpyxl.worksheet.table import Table, TableStyleInfo
    except ImportError:
        raise RuntimeError("Excel export needs openpyxl:\npython -m pip install openpyxl")

    book = Workbook()
    book.remove(book.active)

    def add_sheet(title, headers, rows):
        ws = book.create_sheet(title)
        seen, unique = set(), []
        for heading in headers:  # Excel tables need unique headings
            label, n = heading, 2
            while label.lower() in seen:
                label, n = f"{heading} ({n})", n + 1
            seen.add(label.lower())
            unique.append(label)
        data = [unique] + [list(r) for r in rows]
        for r, row in enumerate(data, 3):
            for c, value in enumerate(row, 1):
                if isinstance(value, str):
                    value = ILLEGAL_CHARACTERS_RE.sub("", value)
                cell = ws.cell(r, c, value)
                if isinstance(value, str):
                    cell.data_type = "s"  # never run file text as a formula
        for c in range(1, len(unique) + 1):
            longest = max(len(str(row[c - 1])) for row in data)
            ws.column_dimensions[get_column_letter(c)].width = min(max(longest + 3, 14), 60)
        ws["A1"] = title.upper()
        ws["A1"].font = Font(size=16, bold=True, color="14213D")
        ws.row_dimensions[1].height = 28
        if len(data) > 1:
            table = Table(displayName=title.replace(" ", ""),
                          ref=f"A3:{get_column_letter(len(unique))}{2 + len(data)}")
            table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
            ws.add_table(table)
        else:
            for cell in ws[3]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="0F766E")
        ws.freeze_panes = "A4"
        ws.sheet_view.showGridLines = False
        return ws

    total = max(len(result["rows"]), 1)
    shares = [(name, count, count / total) for name, count in result["entities"].most_common()]
    dash = add_sheet("Dashboard", ["Metric", "Result"], result["summary"].items())
    dash["A2"] = f"Generated {datetime.now():%d %b %Y, %I:%M %p}. Automated flags need manual checking."
    dash["A2"].alignment = Alignment(wrap_text=False)
    add_sheet("Raw Data", result["headers"] + ["KYC Text Detected"],
              [row + [note] for row, note in zip(result["rows"], result["kyc_column"])])
    entity = add_sheet("Entity Analysis", ["Entity category", "Record count", "Share of total"], shares)
    add_sheet("KYC Analysis", ["Detected KYC phrase", "Occurrences"], result["kyc"].most_common())
    pivot = add_sheet("Pivot Summary", ["Summary", "Item", "Count"],
                      [("Entity", n, c) for n, c, _ in shares] +
                      [("KYC phrase", n, c) for n, c in result["kyc"].most_common()])
    add_sheet("Issue Details", ["Issue type", "Row number(s)", "Value / field", "Details"], result["issues"])
    add_sheet("Name Review", ["Source row", "Registration number", "Entity", "Beneficiary name", "Review reason"],
              result["review"])
    for row in entity.iter_rows(min_row=4, min_col=3, max_col=3):
        row[0].number_format = "0.0%"
    if shares:
        chart = BarChart()
        chart.type, chart.title, chart.legend = "bar", "Records by entity", None
        chart.add_data(Reference(entity, min_col=2, min_row=3, max_row=3 + len(shares)), titles_from_data=True)
        chart.set_categories(Reference(entity, min_col=1, min_row=4, max_row=3 + len(shares)))
        chart.x_axis.delete = chart.y_axis.delete = False
        chart.width = 18
        entity.add_chart(chart, "E3")
    book.save(path)


JOKES = ["Hi! I'm Putu.\nAsk me anything!", "Two spaces walk into a name.\nOne has to leave.",
         "KYC: Kindly\nYo, Complete!", "I checked it twice.\nSanta would be proud.",
         "Ctrl+S is self-care.", "BRNACH?\nI think you mean BRANCH."]
CANDY = ["#FF5C8A", "#FFC93C", "#2EC4B6", "#3A86FF", "#8338EC", "#FF8A3D"]


def draw_buddy(canvas, x, y, t):
    """Putu, a magnifying-glass pal: bobs, blinks and waves."""
    canvas.delete("buddy")
    y += math.sin(t / 5) * 5
    wave = math.sin(t / 3) * 12

    def line(points, color, width):
        canvas.create_line(*points, fill=color, width=width, capstyle="round", tags="buddy")

    def oval(a, b, rx, ry, color, outline="", width=1):
        canvas.create_oval(a - rx, b - ry, a + rx, b + ry, fill=color, outline=outline,
                           width=width, tags="buddy")

    line((x + 28, y + 28, x + 55, y + 58), "#FF8A3D", 16)
    line((x - 38, y + 10, x - 60, y - 12 + wave), "#2EC4B6", 8)
    oval(x, y, 42, 42, "#BDEBFF", "#FFC93C", 8)
    for dx in (-14, 14):
        if t % 45 < 3:
            line((x + dx - 7, y - 8, x + dx + 7, y - 8), "#14213D", 3)
        else:
            oval(x + dx, y - 8, 8, 10, "white")
            oval(x + dx + 2, y - 6, 4, 5, "#14213D")
        oval(x + dx * 1.7, y + 10, 6, 4, "#FF9EBB")
    canvas.create_arc(x - 16, y - 2, x + 16, y + 24, start=180, extent=180, fill="#E63968",
                      outline="", tags="buddy")


def putu_reply(question, result):
    """Offline, rule-based answers. Nothing is sent anywhere."""
    q = " ".join(question.lower().split())

    def has(*words):
        return any(re.search(r"\b" + word, q) for word in words)

    if has("hi\\b", "hello", "hey", "namaste"):
        return "Hello! I'm Putu. Ask me about your file, or type 'help'."
    if has("thank"):
        return "You're welcome! Happy checking."
    if has("open", "select", "upload", "load"):
        return "Click 'Select data file' on the left, pick an Excel, CSV or TXT file, then click 'Analyse file'."
    if has("clean", "fix", "remove", "correct"):
        return ("Click 'Save cleaned data'. It adds a suggested name without extra spaces or KYC phrases. "
                "Your original names stay unchanged, so check the suggestions before using them.")
    if has("export", "report", "download", "save"):
        return ("'Export Excel report' saves the full analysis. 'Save KYC follow-up list' saves records with "
                "KYC notes. On the Issues page, 'Save this list' saves what you have filtered.")
    if has("help", "what can"):
        return ("Try: 'summary', 'how many KYC', 'extra spaces', 'duplicates', 'top entity', "
                "'find <name or reg no>', 'how to clean' or 'how to export'.")
    if not result:
        return "I don't have a file yet. Select one and click 'Analyse file', then ask me again."

    rows, issues = result["rows"], result["issues"]
    reg, entity, name = result["columns"]
    term = re.match(r"(?:find|search|show record of|who is) (.+)", q)
    number = re.search(r"\b[a-z]{2}\d{9}\b", q)
    if term or number:
        wanted = number.group() if number else term.group(1).strip(" ?.")
        hits = [(n, r) for n, r in enumerate(rows, 2)
                if wanted in " ".join(f"{r[reg]} {r[name]}".lower().split())]
        if not hits:
            return f"I found no record matching '{wanted}'."
        lines = [f"Row {n}: {r[reg]} | {r[entity]} | {r[name]}" for n, r in hits[:5]]
        return f"{len(hits):,} match(es):\n" + "\n".join(lines)

    counts = Counter(i[0] for i in issues)
    for words, kind in ((("kyc",), "KYC note in name"), (("space",), "Extra spaces in name"),
                        (("duplicate", "repeat"), "Duplicate registration number"),
                        (("invalid", "wrong"), "Invalid registration number"),
                        (("blank", "empty", "missing"), "Blank field"),
                        (("typo", "spelling"), "Possible typo / joined text")):
        if has(*words):
            return f"{kind}: {counts[kind]:,}. Open the Issues page and choose it in the filter to see them."
    for label, count in result["entities"].most_common():
        if re.search(r"(?<!\w)" + re.escape(label.lower()) + r"(?!\w)", q):
            return f"{label}: {count:,} records."
    if has("entity", "entities", "category", "categories"):
        top = "\n".join(f"{e}: {c:,}" for e, c in result["entities"].most_common(5))
        return f"There are {len(result['entities'])} entity categories. The biggest are:\n{top}"
    if has("summary", "issue", "problem", "error", "total", "record", "how many"):
        found = "\n".join(f"{k}: {v:,}" for k, v in counts.most_common()) or "No issues found."
        return f"{len(rows):,} records checked.\n{found}"
    return "I'm not sure about that one. Type 'help' to see what I can answer."


NOTES = [523, 659, 784, 659, 880, 784, 659, 523, 587, 698, 880, 698, 784, 659, 587, 523]
BEAT = 0.25


def make_tune(path, loops=2):
    """Write an original happy melody as a WAV file."""
    rate = 22050
    frames = bytearray()
    for note in NOTES * loops:
        count = int(rate * BEAT)
        for i in range(count):
            fade = min(1, i / 200) * (1 - i / count)
            value = math.sin(2 * math.pi * note * i / rate) + 0.3 * math.sin(math.pi * note * i / rate)
            frames += int(value * fade * 9000).to_bytes(2, "little", signed=True)
    with wave.open(str(path), "wb") as file:
        file.setnchannels(1)
        file.setsampwidth(2)
        file.setframerate(rate)
        file.writeframes(bytes(frames))


class Dancers:
    """A floating bunny and hobbit. Click to dance, drag to move, right-click to hide."""
    KEY = "#01FF01"

    def __init__(self, root, fun):
        self.root, self.fun = root, fun
        self.start, self.hidden, self.tick = None, False, 0
        self.broken, self.pieces, self.aiming, self.swing = set(), [], False, None
        self.smash_sound = Path(tempfile.gettempdir()) / "audit_smash.wav"
        noise = bytearray()
        for i in range(8000):
            noise += int(random.uniform(-1, 1) * 9000 * (1 - i / 8000) ** 2).to_bytes(2, "little", signed=True)
        with wave.open(str(self.smash_sound), "wb") as file:
            file.setparams((1, 2, 22050, 0, "NONE", "not compressed"))
            file.writeframes(bytes(noise))
        self.tune = Path(tempfile.gettempdir()) / "putu_tune.wav"
        make_tune(self.tune)
        self.win = tk.Toplevel(root)
        self.win.overrideredirect(True)
        self.win.attributes("-topmost", True)
        x, y = root.winfo_screenwidth() - 270, root.winfo_screenheight() - 330
        self.win.geometry(f"240x240+{x}+{y}")
        background = self.KEY
        try:
            self.win.attributes("-transparentcolor", self.KEY)  # Windows: see-through window
        except tk.TclError:
            background = "#FFF7E6"
        self.canvas = tk.Canvas(self.win, width=240, height=240, bg=background,
                                highlightthickness=0, cursor="hand2")
        self.canvas.pack()
        self.canvas.bind("<ButtonPress-1>", self.press)
        self.canvas.bind("<B1-Motion>", self.drag)
        self.canvas.bind("<ButtonRelease-1>", self.release)
        self.canvas.bind("<Button-3>", lambda e: self.hide())
        fun.trace_add("write", lambda *a: self.toggle())
        self.loop()

    def press(self, event):
        self.grab, self.moved = (event.x, event.y), False

    def drag(self, event):
        dx, dy = event.x - self.grab[0], event.y - self.grab[1]
        if abs(dx) + abs(dy) > 4 or self.moved:
            self.moved = True
            self.win.geometry(f"+{self.win.winfo_x() + dx}+{self.win.winfo_y() + dy}")

    def release(self, event):
        if not self.moved:
            if event.y > 202:
                self.hammer_button()
            elif self.aiming:
                self.strike("bunny" if event.x < 120 else "hobbit")
            elif self.start:
                self.stop()
            elif not self.broken:
                self.play()

    def hammer_button(self):
        if len(self.broken) == 2:
            self.broken, self.pieces = set(), []
        else:
            self.aiming = not self.aiming

    def strike(self, kind):
        if kind not in self.broken and not self.swing:
            self.stop()
            self.swing = [kind, 0]

    def shatter(self, kind):
        self.broken.add(kind)
        self.sound(str(self.smash_sound))
        x = 70 if kind == "bunny" else 170
        colors = ["#FFFFFF", "#FF9EBB"] if kind == "bunny" else ["#3E9B5F", "#F2B98F", "#8B5A2B"]
        for _ in range(28):
            self.pieces.append([x + random.randint(-20, 20), 120 + random.randint(-40, 30),
                                random.uniform(-4, 4), random.uniform(-9, 0), random.choice(colors)])
        if len(self.broken) == 2:
            self.aiming = False

    def sound(self, path):
        try:
            import winsound
            winsound.PlaySound(path, winsound.SND_FILENAME | winsound.SND_ASYNC if path else 0)
        except (ImportError, RuntimeError):
            self.root.bell()

    def play(self):
        if self.fun.get() and not self.hidden:
            self.broken, self.pieces, self.aiming, self.swing = set(), [], False, None
            self.start = time.time()
            self.sound(str(self.tune))

    def stop(self):
        if self.start:
            self.start = None
            self.sound(None)

    def hide(self):
        self.stop()
        self.hidden = True

    def toggle(self):
        self.hidden = False  # ticking Fun mode again brings them back
        if not self.fun.get():
            self.stop()

    def loop(self):
        if self.hidden or not self.fun.get() or self.root.state() == "iconic":
            self.win.withdraw()
        else:
            self.win.deiconify()
            self.draw()
        self.root.after(40, self.loop)

    def draw(self):
        c = self.canvas
        c.delete("all")
        self.tick += 1
        hop, sway, arms = math.sin(self.tick / 12) * 4, 0, 0
        if self.start:
            elapsed = time.time() - self.start
            beat = int(elapsed / BEAT)
            if beat >= len(NOTES) * 2:
                self.start = None
            else:
                lift = (NOTES[beat % len(NOTES)] - 480) / 14  # higher note, higher hop
                hop = math.sin(math.pi * (elapsed % BEAT) / BEAT) * lift
                sway = 10 if beat % 2 else -10
                arms = 22 if beat % 4 < 2 else -8
                c.create_text(30 + beat % 4 * 60, 18, text="♪" if beat % 2 else "♫",
                              fill=CANDY[beat % len(CANDY)], font=("Arial", 18, "bold"))

        def oval(x, y, rx, ry, color):
            c.create_oval(x - rx, y - ry, x + rx, y + ry, fill=color, outline="#4A3B52", width=2)

        def limb(*points):
            c.create_line(*points, fill="#4A3B52", width=7, capstyle="round")

        for x, y, kind in ((70 + sway, 130 - hop, "bunny"), (170 - sway, 138 - (hop if not self.start else hop * .7), "hobbit")):
            if kind in self.broken:
                continue
            limb(x - 18, y + 8, x - 38, y + 8 - arms)
            limb(x + 18, y + 8, x + 38, y + 8 + (arms if self.start else 0))
            if kind == "bunny":
                for dx in (-13, 13):
                    oval(x + dx + sway / 3, y - 66, 9, 28, "#FFFFFF")
                    oval(x + dx + sway / 3, y - 66, 4, 19, "#FF9EBB")
                oval(x, y + 20, 24, 28, "#FFFFFF")
                for dx in (-16, 16):
                    oval(x + dx, y + 48, 15, 8, "#FFFFFF")
                oval(x, y - 20, 28, 26, "#FFFFFF")
            else:
                oval(x, y + 20, 23, 27, "#3E9B5F")
                for dx in (-15, 15):
                    oval(x + dx, y + 48, 16, 9, "#F2B98F")
                oval(x, y - 18, 25, 25, "#F2B98F")
                for dx, dy in ((-22, -30), (-9, -40), (7, -41), (21, -31)):
                    oval(x + dx, y + dy, 11, 10, "#8B5A2B")
            for dx in (-9, 9):
                oval(x + dx, y - 23, 3, 4, "#14213D")
            oval(x, y - 13, 3, 2, "#E63968")
            c.create_arc(x - 9, y - 16, x + 9, y - 2, start=180, extent=180, style="arc", width=2)

        for p in self.pieces:  # fall, then rest on the floor
            if p[1] < 190:
                p[0], p[1], p[3] = p[0] + p[2], p[1] + p[3], p[3] + 1
            c.create_polygon(p[0], p[1] - 7, p[0] + 8, p[1] + 4, p[0] - 6, p[1] + 6,
                             fill=p[4], outline="#4A3B52")
        if self.swing:
            kind, frame = self.swing
            x = 70 if kind == "bunny" else 170
            angle = math.radians(60 - frame * 14)
            hx, hy = x + 55 - 60 * math.cos(angle), 120 - 60 * math.sin(angle)
            c.create_line(x + 55, 120, hx, hy, fill="#8B5A2B", width=9, capstyle="round")
            c.create_line(hx - 14 * math.sin(angle), hy + 14 * math.cos(angle),
                          hx + 14 * math.sin(angle), hy - 14 * math.cos(angle), fill="#334155", width=22)
            self.swing[1] += 1
            if frame >= 8:
                self.swing = None
                self.shatter(kind)
        label = ("Bring them back" if len(self.broken) == 2 else
                 "Now click a mascot!" if self.aiming else "\U0001F528 Hammer")
        c.create_rectangle(45, 206, 195, 236, fill="#B8145A" if self.aiming else "#14213D", outline="white", width=2)
        c.create_text(120, 221, text=label, fill="white", font=("Comic Sans MS", 10, "bold"))


class App:
    def __init__(self, root):
        self.root, self.path, self.result = root, None, None
        root.title("Audit Analysis App")
        root.geometry("1180x740")
        root.minsize(900, 560)
        try:
            root.state("zoomed")  # fill the screen, above the taskbar
        except tk.TclError:
            pass
        root.configure(bg=PAGE)
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TNotebook", background=PAGE, borderwidth=0, tabmargins=0)
        style.configure("TNotebook.Tab", padding=(20, 9), font=("Comic Sans MS", 10, "bold"), borderwidth=0,
                        background="#FFE08A", foreground=INK, focuscolor=CARD)
        style.map("TNotebook.Tab", background=[("selected", "#B8145A")], foreground=[("selected", "white")],
                  padding=[("selected", (20, 9))], expand=[("selected", (0, 0, 0, 0))])
        style.configure("Treeview", rowheight=32, font=("Comic Sans MS", 10), foreground=INK, borderwidth=0)
        style.configure("Treeview.Heading", padding=8, font=("Comic Sans MS", 9, "bold"),
                        background="#FFE08A", relief="flat")
        style.map("Treeview", background=[("selected", "#BDEBFF")], foreground=[("selected", INK)])

        self.side_buttons = []
        side = tk.Frame(root, bg=SIDE, width=236)
        side.pack(side="left", fill="y")
        side.pack_propagate(False)
        self.label(side, "Audit\nAnalysis App", 18, "white", "bold").pack(padx=22, pady=28, anchor="w")
        self.button(side, "Select data file", self.select, "#7B46AD")
        self.analyse_button = self.button(side, "Analyse file", self.analyse, "#B8145A")
        self.export_button = self.button(side, "Export Excel report", self.export, "#7B46AD")
        self.clean_button = self.button(side, "Save cleaned data", self.save_clean, "#7B46AD")
        self.kyc_button = self.button(side, "Save KYC follow-up list", self.save_kyc, "#7B46AD")
        self.analyse_button.configure(state="disabled")
        self.tick, self.grow = 0, 1.0
        self.fun = tk.BooleanVar(value=True)
        tk.Checkbutton(side, text="Fun mode", variable=self.fun, bg=SIDE, fg="white", selectcolor=SIDE,
                       activebackground=SIDE, activeforeground="white",
                       font=("Comic Sans MS", 10, "bold")).pack(side="bottom")
        self.buddy = tk.Canvas(side, width=220, height=220, bg=SIDE, highlightthickness=0, cursor="hand2")
        self.buddy.pack(side="bottom")
        self.say("Hi! I'm Putu.\nClick me to chat!")
        self.buddy.bind("<Button-1>", lambda e: (self.say(random.choice(JOKES)), self.open_chat()))
        self.label(side, "Your file stays on this computer.", 9, "#E9D5FF").pack(side="bottom", pady=18)

        main = tk.Frame(root, bg=PAGE)
        main.pack(side="left", fill="both", expand=True, padx=24, pady=20)
        self.heading = self.label(main, "No file selected", 16, INK, "bold")
        self.heading.pack(anchor="w")
        self.status = self.label(main, "Select an Excel, CSV, TSV or TXT file to begin.", 10, MUTED)
        self.status.pack(anchor="w", pady=(2, 16))

        strip = tk.Frame(main, bg=PAGE)
        strip.pack(fill="x", pady=(0, 16))
        self.numbers = {}
        for i, key in enumerate(["Total records", "Issue entries", "Entity categories", "Total columns"]):
            card = tk.Frame(strip, bg=CARD)
            card.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 10, 0))
            tk.Frame(card, bg=("#2563EB", "#BE123C", "#B8145A", "#D97706")[i], width=6).pack(side="left", fill="y")
            box = tk.Frame(card, bg=CARD)
            box.pack(side="left", padx=18, pady=10)
            strip.columnconfigure(i, weight=1, uniform="kpi")
            self.numbers[key] = self.label(box, "—", 24, "#BE123C" if i == 1 else INK, "bold")
            self.numbers[key].pack(anchor="w")
            self.label(box, key, 9, MUTED).pack(anchor="w")

        self.tabs = ttk.Notebook(main)
        self.tabs.pack(fill="both", expand=True)
        overview, self.issue_tab, entity_tab, detail_tab = [tk.Frame(self.tabs, bg=CARD) for _ in range(4)]
        records_tab = tk.Frame(self.tabs, bg=CARD)
        for frame, name in zip((overview, self.issue_tab, entity_tab, detail_tab),
                               ("Overview", "Issues", "Entities", "File details")):
            self.tabs.add(frame, text=name)
        self.tabs.insert(2, records_tab, text="Find a record")
        find = tk.Frame(records_tab, bg=CARD)
        find.pack(fill="x", padx=16, pady=(14, 0))
        self.label(find, "Name, registration number or entity", 10, INK).pack(side="left")
        self.find = tk.StringVar()
        tk.Entry(find, textvariable=self.find, width=36, font=("Comic Sans MS", 11)).pack(side="left", padx=8)
        self.found_label = self.label(find, "", 9, MUTED)
        self.found_label.pack(side="left")
        self.find.trace_add("write", lambda *a: self.show_records())
        self.record_tree = None
        self.records_tab = records_tab

        self.chart = tk.Canvas(overview, bg=CARD, highlightthickness=0)
        self.chart.pack(fill="both", expand=True, padx=20, pady=16)
        self.chart.bind("<Configure>", lambda event: self.draw())

        bar = tk.Frame(self.issue_tab, bg=CARD)
        bar.pack(fill="x", padx=16, pady=(14, 0))
        self.label(bar, "Search", 10, INK).pack(side="left")
        self.query, self.kind = tk.StringVar(), tk.StringVar(value="All issues")
        tk.Entry(bar, textvariable=self.query, width=30, font=("Comic Sans MS", 10)).pack(side="left", padx=(8, 18))
        ttk.Combobox(bar, textvariable=self.kind, state="readonly", width=32,
                     values=["All issues", *ISSUE_COLORS]).pack(side="left")
        tk.Button(bar, text="Save this list", command=self.save_issues, bg="#B8145A", fg="white",
                  relief="flat", padx=12, font=("Comic Sans MS", 9, "bold")).pack(side="right")
        self.query.trace_add("write", lambda *a: self.show_issues())
        self.kind.trace_add("write", lambda *a: self.show_issues())

        self.issue_tree = self.tree(self.issue_tab, ("Issue type", "Row number(s)", "Value / field", "Details"))
        for kind, color in ISSUE_COLORS.items():
            self.issue_tree.tag_configure(kind, foreground=color)
        self.entity_tree = self.tree(entity_tab, ("Entity category", "Records", "With KYC note", "KYC share"))
        self.record_tree = self.tree(records_tab, ("Source row", "Registration number", "Entity", "Beneficiary name"))
        self.detail_tree = self.tree(detail_tab, ("Check", "Result"))
        self.refresh()
        self.tabs.bind("<<NotebookTabChanged>>", lambda e: self.wipe())
        self.build_chat()
        self.dancers = Dancers(root, self.fun)
        self.idle()

    def build_chat(self):
        page = tk.Frame(self.tabs, bg=CARD)
        self.chat_tab = page
        self.tabs.add(page, text="Ask Putu")
        chips = tk.Frame(page, bg=CARD)
        chips.pack(side="bottom", fill="x", padx=16, pady=(0, 12))
        for text in ("Summary", "How many KYC?", "Top entities", "How to clean?", "Help"):
            tk.Button(chips, text=text, command=lambda t=text: self.ask(t), bg="#FFE08A", fg=INK,
                      relief="flat", padx=10, font=("Comic Sans MS", 9, "bold")).pack(side="left", padx=(0, 8))
        row = tk.Frame(page, bg=CARD)
        row.pack(side="bottom", fill="x", padx=16, pady=10)
        self.question = tk.Entry(row, font=("Comic Sans MS", 12), relief="solid", bd=1)
        self.question.pack(side="left", fill="x", expand=True, ipady=5)
        tk.Button(row, text="Send", command=self.ask, bg="#B8145A", fg="white", relief="flat",
                  padx=22, font=("Comic Sans MS", 11, "bold")).pack(side="left", padx=(10, 0))
        self.question.bind("<Return>", lambda e: self.ask())
        self.chat = tk.Text(page, wrap="word", bg="#FFFDF7", fg=INK, relief="flat", height=8,
                            padx=14, pady=10, font=("Comic Sans MS", 11), state="disabled")
        self.chat.pack(fill="both", expand=True, padx=16, pady=(14, 0))
        self.chat.tag_configure("you", justify="right", background="#BDEBFF", lmargin1=200, spacing1=8)
        self.chat.tag_configure("putu", background="#FFF3D1", rmargin=120, spacing1=8)
        self.add_message("Putu: Hi! I'm Putu. Ask me about your file, or tap a button below.", "putu")

    def add_message(self, text, who):
        self.chat.configure(state="normal")
        self.chat.insert("end", text + "\n", who)
        self.chat.configure(state="disabled")
        self.chat.see("end")

    def ask(self, text=None):
        question = (text or self.question.get()).strip()
        if not question:
            return
        self.question.delete(0, "end")
        self.add_message("You: " + question, "you")
        self.add_message("Putu: " + putu_reply(question, self.result), "putu")

    def open_chat(self):
        self.tabs.select(self.chat_tab)
        self.question.focus_set()

    def say(self, text):
        self.buddy.delete("bubble")
        self.buddy.create_rectangle(8, 6, 212, 66, fill="white", outline="#FFC93C", width=3, tags="bubble")
        self.buddy.create_polygon(95, 66, 125, 66, 110, 82, fill="white", tags="bubble")
        self.buddy.create_text(110, 36, text=text, width=196, justify="center", fill=INK,
                               font=("Comic Sans MS", 9, "bold"), tags="bubble")

    def idle(self):
        if self.fun.get():
            self.tick += 1
        for button in self.side_buttons:  # switched-off buttons get a dark, readable look
            wanted = button.color if str(button["state"]) != "disabled" else "#3D1C5C"
            if button["bg"] != wanted:
                button.configure(bg=wanted)
        draw_buddy(self.buddy, 105, 140, self.tick)
        self.root.after(70, self.idle)

    def wipe(self):
        """Colourful curtain that slides away when the page changes."""
        if not self.fun.get():
            return
        cover = tk.Frame(self.tabs, bg=random.choice(CANDY))
        def step(n):
            if n > 9:
                cover.destroy()
                return
            cover.place(relx=n / 10, y=44, relwidth=1 - n / 10, relheight=1, height=-44)
            self.root.after(18, step, n + 1)
        step(0)

    def animate(self, step=0):
        """Grow the chart and count the big numbers up."""
        if not self.result:
            return
        self.grow = min(1.0, step / 20) if self.fun.get() else 1.0
        for key, label in self.numbers.items():
            label.configure(text=f"{int(self.result['summary'][key] * self.grow):,}")
        self.draw()
        if self.grow < 1:
            self.root.after(30, self.animate, step + 1)

    def party(self):
        counts = Counter(i[0] for i in self.result["issues"])
        worst, n = counts.most_common(1)[0] if counts else ("", 0)
        top, bottom = {
            "Extra spaces in name": (f"{n:,} EXTRA SPACES?!", "SPACE BAR, WE NEED TO TALK"),
            "KYC note in name": (f"{n:,} KYC NOTES IN NAMES", "THAT IS NOT A SURNAME"),
            "": ("ZERO ISSUES?!", "FRAME THIS FILE"),
        }.get(worst, (f"{n:,} x {worst.upper()}", "CHECKY HAS QUESTIONS"))
        window = tk.Toplevel(self.root)
        window.title("Ta-da!")
        window.resizable(False, False)
        canvas = tk.Canvas(window, width=560, height=380, bg="#3A86FF", highlightthickness=0)
        canvas.pack()
        tk.Button(window, text="Yay! Show my results", command=window.destroy, bg="#B8145A", fg="white",
                  relief="flat", pady=8, font=("Comic Sans MS", 12, "bold")).pack(fill="x")
        bits = []
        for _ in range(60):
            x, y = random.randint(0, 560), random.randint(-380, 0)
            bit = canvas.create_rectangle(x, y, x + 8, y + 12, fill=random.choice(CANDY), outline="")
            bits.append((bit, random.randint(3, 8)))
        for text, y in ((top, 45), (bottom, 340)):
            canvas.create_text(282, y + 2, text=text, width=540, fill=INK, font=("Impact", 24))
            canvas.create_text(280, y, text=text, width=540, fill="white", font=("Impact", 24))
        def dance(t):
            if not window.winfo_exists():
                return
            for bit, speed in bits:
                canvas.move(bit, math.sin((t + speed) / 4) * 2, speed)
                if canvas.coords(bit)[1] > 380:
                    canvas.move(bit, 0, -400)
            draw_buddy(canvas, 280 + math.sin(t / 6) * 60, 190, t)
            window.after(40, dance, t + 1)
        dance(0)

    def label(self, parent, text, size, color, weight="normal"):
        return tk.Label(parent, text=text, bg=parent["bg"], fg=color, justify="left",
                        font=("Comic Sans MS", size, weight))

    def button(self, parent, text, command, color):
        button = tk.Button(parent, text=text, command=command, bg=color, fg="white", relief="flat",
                           activebackground="#9A3412", activeforeground="white", pady=6,
                           cursor="hand2", font=("Comic Sans MS", 10, "bold"))
        button.configure(disabledforeground="#E6DCF2")
        button.color = color
        self.side_buttons.append(button)
        button.pack(fill="x", padx=18, pady=5)
        return button

    def tree(self, parent, columns):
        frame = tk.Frame(parent, bg=CARD)
        frame.pack(fill="both", expand=True, padx=16, pady=14)
        tree = ttk.Treeview(frame, columns=columns, show="headings")
        for column in columns:
            tree.heading(column, text=column, anchor="w",
                         command=lambda t=tree, c=column: self.sort(t, c, False))
            tree.column(column, width=200, minwidth=90)
        scroll = ttk.Scrollbar(frame, command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        tree.pack(side="left", fill="both", expand=True)
        tree.tag_configure("odd", background="#FFF3D1")
        tree.bind("<Double-1>", self.details)
        return tree

    def fill(self, tree, rows, tagged=False):
        tree.delete(*tree.get_children())
        for n, row in enumerate(rows):
            tags = ((row[0],) if tagged else ()) + (("odd",) if n % 2 else ())
            tree.insert("", "end", values=row, tags=tags)

    def sort(self, tree, column, reverse):
        def key(item):
            value = tree.set(item, column)
            number = value.split(",")[0].rstrip("%")
            return (0, float(number), "") if number.replace(".", "", 1).isdigit() else (1, 0, value.lower())
        for n, item in enumerate(sorted(tree.get_children(), key=key, reverse=reverse)):
            tree.move(item, "", n)
            tags = [t for t in tree.item(item, "tags") if t != "odd"]
            tree.item(item, tags=tags + (["odd"] if n % 2 else []))
        tree.heading(column, command=lambda: self.sort(tree, column, not reverse))

    def details(self, event):
        tree = event.widget
        item = tree.identify_row(event.y)
        if not item:
            return
        lines = [f"{c}: {tree.set(item, c)}" for c in tree["columns"]]
        text = "\n".join(lines)
        if messagebox.askyesno("Full details", text + "\n\nCopy to clipboard?"):
            self.root.clipboard_clear()
            self.root.clipboard_append(text)

    def show_records(self):
        if not self.record_tree:
            return
        result, query = self.result, self.find.get().strip().lower()
        matches = []
        if result:
            reg, entity, name = result["columns"]
            for number, row in enumerate(result["rows"], 2):
                if query in f"{row[reg]} {row[entity]} {row[name]}".lower():
                    matches.append((number, row[reg], row[entity], row[name]))
        self.fill(self.record_tree, matches[:500])
        self.found_label.configure(text=f"{len(matches):,} found, showing up to 500" if result else "")

    def show_issues(self):
        issues = self.result["issues"] if self.result else []
        query, kind = self.query.get().lower(), self.kind.get()
        self.fill(self.issue_tree, [i for i in issues if kind in ("All issues", i[0])
                                    and query in " ".join(i).lower()], True)

    def draw(self):
        canvas = self.chart
        canvas.delete("all")
        width, height = max(canvas.winfo_width(), 600), canvas.winfo_height()
        if not self.result:
            canvas.create_text(width / 2, 100, text="Select a file, then choose Analyse file.",
                               fill=MUTED, font=("Comic Sans MS", 13))
            return
        issues, total = self.result["issues"], len(self.result["rows"])
        flagged = len({n for i in issues for n in i[1].split(", ")})
        share = (total - flagged) / total if total else 0
        size = min(190, max(120, height - 90))
        box = (10, 40, 10 + size, 40 + size)
        canvas.create_oval(*box, fill="#F59E0B", outline="")
        if share >= 1 and self.grow >= 1:
            canvas.create_oval(*box, fill="#B8145A", outline="")
        elif share > 0:
            canvas.create_arc(*box, start=90, extent=-359.9 * share * self.grow, fill="#B8145A", outline="")
        mid, cy = 10 + size / 2, 40 + size / 2
        canvas.create_oval(mid - size * .34, cy - size * .34, mid + size * .34, cy + size * .34, fill=CARD, outline="")
        canvas.create_text(mid, cy - 8, text=f"{share:.0%}", fill=INK, font=("Comic Sans MS", 20, "bold"))
        canvas.create_text(mid, cy + 18, text="clean", fill=MUTED, font=("Comic Sans MS", 10))
        canvas.create_text(mid, size + 60, text=f"{flagged:,} of {total:,} records flagged",
                           fill=INK, font=("Comic Sans MS", 10))
        left = size + 50
        start, span = left + 250, max(60, width - left - 320)
        canvas.create_text(left, 10, anchor="w", text="What needs attention (click a row to see it)",
                           fill=INK, font=("Comic Sans MS", 12, "bold"))
        counts = Counter(i[0] for i in issues)
        top = max(counts.values(), default=1)
        for n, (kind, color) in enumerate(ISSUE_COLORS.items()):
            y, count, tag = 46 + n * 36, counts[kind], f"row{n}"
            canvas.create_text(left, y, anchor="w", text=kind, fill=INK, font=("Comic Sans MS", 10), tags=tag)
            canvas.create_rectangle(start, y - 8, start + span, y + 8, fill="#EAF0F2", outline="", tags=tag)
            if count:
                canvas.create_rectangle(start, y - 8, start + max(4, span * count / top * self.grow), y + 8,
                                        fill=color, outline="", tags=tag)
            canvas.create_text(width - 10, y, anchor="e", text=f"{count:,}", fill=INK,
                               font=("Comic Sans MS", 10, "bold"), tags=tag)
            canvas.tag_bind(tag, "<Button-1>", lambda e, k=kind: self.open_issues(k))

    def open_issues(self, kind):
        self.query.set("")
        self.kind.set(kind)
        self.tabs.select(self.issue_tab)

    def refresh(self):
        summary = self.result["summary"] if self.result else {}
        for key, label in self.numbers.items():
            label.configure(text=f"{summary[key]:,}" if summary else "—")
        rows = []
        if self.result:
            column = self.result["columns"][1]
            noted = Counter(r[column].strip() for r, k in zip(self.result["rows"], self.result["kyc_column"]) if k)
            rows = [(e, c, noted[e], f"{noted[e] / c:.0%}") for e, c in self.result["entities"].most_common()]
        self.fill(self.entity_tree, rows)
        self.show_records()
        for button in (self.clean_button, self.kyc_button):
            button.configure(state="normal" if self.result else "disabled")
        self.fill(self.detail_tree, list(summary.items()))
        self.show_issues()
        self.draw()
        self.export_button.configure(state="normal" if self.result else "disabled")

    def select(self):
        path = filedialog.askopenfilename(filetypes=[("Data files", "*.xlsx *.xlsm *.txt *.csv *.tsv"), ("All files", "*.*")])
        if path:
            self.path, self.result, self.sheet = path, None, None
            if path.lower().endswith((".xlsx", ".xlsm")):
                try:
                    names = sheet_names(path)
                    if len(names) > 1:
                        listing = "\n".join(f"{n}. {name}" for n, name in enumerate(names, 1))
                        pick = simpledialog.askinteger("Choose a sheet", listing + "\n\nSheet number:",
                                                       minvalue=1, maxvalue=len(names))
                        self.sheet = names[(pick or 1) - 1]
                except Exception as error:
                    messagebox.showerror("Could not open workbook", str(error))
            self.heading.configure(text=Path(path).name)
            self.status.configure(text="Ready to analyse.")
            self.analyse_button.configure(state="normal")
            self.refresh()

    def analyse(self):
        try:
            self.result = analyse_file(self.path, self.sheet)
            self.status.configure(text="Analysis complete. Check flagged items against original records.")
            self.say("All checked!\nHigh five!")
        except Exception as error:
            self.result = None
            messagebox.showerror("Analysis failed", str(error))
        self.refresh()
        self.animate()
        if self.result and self.fun.get():
            self.party()
            self.dancers.play()

    def ask_csv(self, name, headers, rows):
        path = filedialog.asksaveasfilename(defaultextension=".csv", initialfile=name,
                                            filetypes=[("CSV file", "*.csv")])
        if path:
            try:
                save_csv(path, headers, rows)
                messagebox.showinfo("Saved", f"{len(rows):,} rows saved to:\n{path}")
            except OSError as error:
                messagebox.showerror("Could not save", f"Close the file if it is open.\n{error}")

    def save_clean(self):
        result = self.result
        column = result["columns"][2]
        rows = [row + [clean_name(row[column]), note] for row, note in zip(result["rows"], result["kyc_column"])]
        self.ask_csv("cleaned_data.csv", result["headers"] + ["Suggested clean name", "KYC note"], rows)

    def save_kyc(self):
        result = self.result
        column = result["columns"][2]
        rows = [row + [clean_name(row[column]), note]
                for row, note in zip(result["rows"], result["kyc_column"]) if note]
        self.ask_csv("kyc_follow_up.csv", result["headers"] + ["Suggested clean name", "KYC note"], rows)

    def save_issues(self):
        rows = [self.issue_tree.item(i, "values") for i in self.issue_tree.get_children()]
        self.ask_csv("issues.csv", list(self.issue_tree["columns"]), rows)

    def export(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")],
                                            initialfile="beneficiary_report.xlsx")
        if not path:
            return
        try:
            export_excel(path, self.result)
            messagebox.showinfo("Report saved", f"Saved to:\n{path}")
        except PermissionError:
            messagebox.showerror("Export failed", "Close the report in Excel, or use another file name.")
        except Exception as error:
            messagebox.showerror("Export failed", str(error))


if __name__ == "__main__":
    window = tk.Tk()
    App(window)
    window.mainloop()
