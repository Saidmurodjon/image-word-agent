#!/usr/bin/env python3
"""
Image -> Word Agent — Grafik interfeys v3
Til: UZ / RU / EN / Barcha
Shablon: 1, 2, 3, 4 rasm/qator
Tema: White / Dark / System
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading, subprocess, os, json, base64, time, re, requests
from pathlib import Path
from datetime import datetime

try:
    from PIL import Image as PILImage
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

# ════════════════════════════════════════
#  TEMALAR
# ════════════════════════════════════════
THEMES = {
    "dark": {
        "BG":      "#0F1117", "BG2":    "#1A1D27",
        "BG3":     "#252836", "BORDER": "#2E3145",
        "TEXT":    "#E8EAF0", "TEXT2":  "#8B8FA8",
        "ACCENT":  "#4F8EF7", "ACCENT2":"#7B5CF0",
        "GREEN":   "#22C55E", "YELLOW": "#F59E0B", "RED": "#EF4444",
        "SEL":     "#2E3145",
    },
    "white": {
        "BG":      "#FFFFFF", "BG2":    "#F4F5F7",
        "BG3":     "#E8EAF0", "BORDER": "#D1D5DB",
        "TEXT":    "#111827", "TEXT2":  "#6B7280",
        "ACCENT":  "#2563EB", "ACCENT2":"#7C3AED",
        "GREEN":   "#16A34A", "YELLOW": "#D97706", "RED": "#DC2626",
        "SEL":     "#DBEAFE",
    },
}

def get_system_theme():
    """Windows system dark/light mode aniqlash"""
    try:
        import winreg
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize")
        val, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
        return "white" if val == 1 else "dark"
    except:
        return "dark"

OLLAMA_URL = "http://localhost:11434"
SUPPORTED  = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tiff", ".gif"}

CAPTION_PROMPTS = {
    "uz": 'Analyze this image carefully. Reply ONLY in JSON: {"name": "rasmni tavsiflovchi qisqa uzbekcha nom, 4-7 so\'z"}',
    "ru": 'Analyze this image carefully. Reply ONLY in JSON: {"name": "краткое описание изображения на русском, 4-7 слов"}',
    "en": 'Analyze this image carefully. Reply ONLY in JSON: {"name": "short descriptive name in English, 4-7 words"}',
}
LANG_LABELS = {"uz": "O'zbek", "ru": "Русский", "en": "English"}
CAPTION_PREFIX = {"uz": "rasm", "ru": "Рис.", "en": "Fig."}

PAGE_W   = 6.69
COL_GAP  = 0.12

def col_width(n):
    return (PAGE_W - COL_GAP * (n - 1)) / n


# ════════════════════════════════════════
#  AGENT
# ════════════════════════════════════════
class Agent:
    def __init__(self, model="llava:7b"):
        self.model = model

    def check_ollama(self):
        try:
            r = requests.get(f"{OLLAMA_URL}/api/tags", timeout=4)
            if r.status_code == 200:
                models = [m["name"] for m in r.json().get("models", [])]
                has = any(self.model.split(":")[0] in m for m in models)
                return True, models, has
        except:
            pass
        return False, [], False

    def get_name(self, img_path, lang="uz", log_fn=None):
        try:
            with open(img_path, "rb") as f:
                b64 = base64.b64encode(f.read()).decode()
            r = requests.post(f"{OLLAMA_URL}/api/generate", json={
                "model": self.model,
                "prompt": CAPTION_PROMPTS[lang],
                "images": [b64], "stream": False,
                "options": {"temperature": 0.2, "num_predict": 80, "num_ctx": 1024}
            }, timeout=90)
            if r.status_code == 200:
                text = r.json().get("response", "")
                m = re.search(r'\{[^{}]*\}', text, re.DOTALL)
                if m:
                    return json.loads(m.group()).get("name", self._fname(img_path))
        except Exception as e:
            if log_fn:
                log_fn(f"  xato: {e}", "warn")
        return self._fname(img_path)

    def _fname(self, p):
        return Path(p).stem.replace("_", " ").replace("-", " ")


# ════════════════════════════════════════
#  WORD BUILDER
# ════════════════════════════════════════
def build_word(groups, output_path, langs, layout, log_fn, progress_fn):
    from docx import Document
    from docx.shared import Inches, Pt, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    import io

    doc = Document()
    sec = doc.sections[0]
    sec.page_width    = Cm(21)
    sec.page_height   = Cm(29.7)
    sec.left_margin   = Cm(2)
    sec.right_margin  = Cm(2)
    sec.top_margin    = Cm(2)
    sec.bottom_margin = Cm(2)
    doc.styles['Normal'].font.name = 'Times New Roman'
    doc.styles['Normal'].font.size = Pt(14)

    counter = [0]
    total   = sum(len(g["images"]) for g in groups)

    def no_border(cell):
        tc   = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcB  = OxmlElement('w:tcBorders')
        for side in ['top','left','bottom','right','insideH','insideV']:
            b = OxmlElement(f'w:{side}')
            b.set(qn('w:val'), 'nil')
            tcB.append(b)
        tcPr.append(tcB)

    def caption_text(idx, img_path, names_dict, langs):
        parts = []
        for lang in langs:
            nm = names_dict.get(lang, [""])[0] if names_dict.get(lang) else Path(img_path).stem
            pre = CAPTION_PREFIX[lang]
            parts.append(f"{idx}-{pre}. {nm}" if lang == "uz"
                         else f"{pre} {idx}. {nm}")
        return "   /   ".join(parts)

    for group in groups:
        topic  = group.get("topic", "")
        images = group["images"]
        names  = group["names"]   # {lang: [name, name, ...]}

        if topic:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after  = Pt(4)
            r = p.add_run(topic)
            r.bold = True
            r.font.name = 'Times New Roman'
            r.font.size = Pt(14)

        chunks = [images[i:i+layout] for i in range(0, len(images), layout)]

        for ci, chunk in enumerate(chunks):
            n     = len(chunk)
            w_in  = col_width(n)
            base  = ci * layout

            if n == 1:
                counter[0] += 1
                idx = counter[0]
                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.space_before = Pt(4)
                p_img.paragraph_format.space_after  = Pt(2)
                try:
                    p_img.add_run().add_picture(str(chunk[0]), width=Inches(PAGE_W))
                except:
                    p_img.add_run(f"[{Path(chunk[0]).name}]")

                # Caption
                name_dict_row = {lang: [names[lang][base]] if names.get(lang) and len(names[lang]) > base else [Path(chunk[0]).stem] for lang in langs}
                parts = []
                for lang in langs:
                    nm  = name_dict_row[lang][0]
                    pre = CAPTION_PREFIX[lang]
                    parts.append(f"{idx}-{pre}. {nm}" if lang == "uz" else f"{pre} {idx}. {nm}")
                p_cap = doc.add_paragraph()
                p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_cap.paragraph_format.space_before = Pt(2)
                p_cap.paragraph_format.space_after  = Pt(12)
                rc = p_cap.add_run("   /   ".join(parts))
                rc.font.name = 'Times New Roman'
                rc.font.size = Pt(12)
                rc.font.italic = True

            else:
                # Rasmlarni bir xil balandlikka keltirish
                resized = []
                if HAS_PIL:
                    try:
                        pils = [PILImage.open(p) for p in chunk]
                        min_h = min(im.size[1] for im in pils)
                        for im, p in zip(pils, chunk):
                            nw = int(im.size[0] * min_h / im.size[1])
                            resized.append((im.resize((nw, min_h), PILImage.LANCZOS), p))
                    except:
                        resized = [(None, p) for p in chunk]
                else:
                    resized = [(None, p) for p in chunk]

                tbl = doc.add_table(rows=2, cols=n)
                tbl.style = 'Table Grid'
                for row in tbl.rows:
                    for cell in row.cells:
                        no_border(cell)

                for col_i, (pil_img, img_path) in enumerate(resized):
                    counter[0] += 1
                    idx = counter[0]

                    # Rasm
                    cell = tbl.rows[0].cells[col_i]
                    p_img = cell.paragraphs[0]
                    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_img.paragraph_format.space_before = Pt(4)
                    p_img.paragraph_format.space_after  = Pt(2)
                    try:
                        if pil_img and HAS_PIL:
                            import io as _io
                            buf = _io.BytesIO()
                            pil_img.save(buf, format="JPEG", quality=93)
                            buf.seek(0)
                            p_img.add_run().add_picture(buf, width=Inches(w_in))
                        else:
                            p_img.add_run().add_picture(str(img_path), width=Inches(w_in))
                    except:
                        p_img.add_run(f"[{Path(img_path).name}]")

                    # Caption
                    cap_cell = tbl.rows[1].cells[col_i]
                    p_cap    = cap_cell.paragraphs[0]
                    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_cap.paragraph_format.space_before = Pt(2)
                    p_cap.paragraph_format.space_after  = Pt(4)
                    parts = []
                    for lang in langs:
                        nm_list = names.get(lang, [])
                        real_i  = base + col_i
                        nm = nm_list[real_i] if len(nm_list) > real_i else Path(img_path).stem
                        pre = CAPTION_PREFIX[lang]
                        parts.append(f"{idx}-{pre}. {nm}" if lang == "uz" else f"{pre} {idx}. {nm}")
                    rc = p_cap.add_run("   /   ".join(parts))
                    rc.font.name = 'Times New Roman'
                    rc.font.size = Pt(12)
                    rc.italic    = True

                doc.add_paragraph().paragraph_format.space_after = Pt(6)

            progress_fn(counter[0] / max(total, 1))

    Path(output_path).parent.mkdir(exist_ok=True)
    doc.save(str(output_path))
    log_fn(f"Saqlandi: {Path(output_path).resolve()}", "ok")


# ════════════════════════════════════════
#  GURUH WIDGET
# ════════════════════════════════════════
class GroupWidget(tk.Frame):
    def __init__(self, master, idx, T, on_delete, **kw):
        super().__init__(master, bg=T["BG2"], **kw)
        self.T      = T
        self.images = []
        self._build(idx, on_delete)

    def _build(self, idx, on_delete):
        T = self.T
        top = tk.Frame(self, bg=T["BG2"])
        top.pack(fill="x", padx=8, pady=(8,4))
        tk.Label(top, text=f"Guruh {idx}", font=("Segoe UI",10,"bold"),
                 fg=T["ACCENT"], bg=T["BG2"]).pack(side="left")
        tk.Button(top, text="✕", command=on_delete, font=("Segoe UI",10),
                  bg=T["BG2"], fg=T["RED"], relief="flat",
                  cursor="hand2", borderwidth=0).pack(side="right")

        tk.Label(self, text="Mavzu (ixtiyoriy):", font=("Segoe UI",10),
                 fg=T["TEXT2"], bg=T["BG2"]).pack(anchor="w", padx=8)
        self.topic_var = tk.StringVar()
        tk.Entry(self, textvariable=self.topic_var, font=("Segoe UI",10),
                 bg=T["BG3"], fg=T["TEXT"], insertbackground=T["TEXT"],
                 relief="flat", borderwidth=0,
                 highlightthickness=1,
                 highlightbackground=T["BORDER"],
                 highlightcolor=T["ACCENT"]).pack(fill="x", padx=8, ipady=5, pady=(2,6))

        br = tk.Frame(self, bg=T["BG2"])
        br.pack(fill="x", padx=8, pady=(0,4))
        for lbl, cmd, col in [
            ("Papka",   self._pick_folder, T["ACCENT"]),
            ("Rasmlar", self._pick_files,  T["BG3"]),
            ("Tozala",  self._clear,       T["BG3"]),
        ]:
            b = tk.Button(br, text=lbl, command=cmd, font=("Segoe UI",10),
                          bg=col, fg=T["TEXT"],
                          activebackground=T["ACCENT2"],
                          activeforeground=T["TEXT"],
                          relief="flat", cursor="hand2",
                          pady=4, padx=10, borderwidth=0)
            b.bind("<Enter>", lambda e, b=b: b.config(bg=T["ACCENT2"]))
            b.bind("<Leave>", lambda e, b=b, c=col: b.config(bg=c))
            b.pack(side="left", padx=(0,6))

        self.lb = tk.Listbox(self, bg=T["BG3"], fg=T["TEXT2"],
                             font=("Consolas",9), height=3,
                             relief="flat", borderwidth=0,
                             highlightthickness=1,
                             highlightbackground=T["BORDER"],
                             selectbackground=T["SEL"])
        self.lb.pack(fill="x", padx=8, pady=(0,8))

    def _pick_folder(self):
        d = filedialog.askdirectory()
        if not d: return
        for ext in SUPPORTED:
            for p in sorted(Path(d).glob(f"*{ext}")) + sorted(Path(d).glob(f"*{ext.upper()}")):
                if str(p) not in self.images:
                    self.images.append(str(p))
                    self.lb.insert("end", f"[P] {p.name}")

    def _pick_files(self):
        files = filedialog.askopenfilenames(
            filetypes=[("Rasmlar","*.jpg *.jpeg *.png *.bmp *.webp *.tiff"),("Barcha","*.*")])
        for f in files:
            if f not in self.images:
                self.images.append(f)
                self.lb.insert("end", f"[R] {Path(f).name}")

    def _clear(self):
        self.images.clear()
        self.lb.delete(0, "end")


# ════════════════════════════════════════
#  ASOSIY ILOVA
# ════════════════════════════════════════
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Rasm → Word Agent")
        self.geometry("760x820")
        self.minsize(640, 680)
        self.agent   = Agent()
        self.running = False
        self.groups_list = []

        # Tema aniqlash
        self._theme_name = get_system_theme()
        self.T = THEMES[self._theme_name]
        self.configure(bg=self.T["BG"])

        self._build_ui()
        self._check_status()
        self._add_group()

    # ─────────── TEMA O'ZGARTIRISH ───────────
    def _apply_theme(self, name):
        self._theme_name = name
        self.T = THEMES[name]
        # Oynani qayta qurish
        for w in self.winfo_children():
            w.destroy()
        self.groups_list.clear()
        self.configure(bg=self.T["BG"])
        self._build_ui()
        self._check_status()
        self._add_group()

    # ─────────── UI ───────────
    def _build_ui(self):
        T = self.T
        FONT      = ("Segoe UI", 10)
        FONT_B    = ("Segoe UI", 10, "bold")
        FONT_MONO = ("Consolas", 9)

        # ── Sarlavha
        hdr = tk.Frame(self, bg=T["BG"])
        hdr.pack(fill="x", padx=22, pady=12)
        tk.Label(hdr, text="Rasm  \u2192  Word",
                 font=("Segoe UI",15,"bold"), fg=T["TEXT"], bg=T["BG"]).pack(side="left")

        # Tema tugmalari
        tgrp = tk.Frame(hdr, bg=T["BG"])
        tgrp.pack(side="right")
        tk.Label(tgrp, text="Tema:", font=FONT, fg=T["TEXT2"], bg=T["BG"]).pack(side="left", padx=(0,6))
        for lbl, val in [("\u2600 White","white"), ("\u263d Dark","dark"), ("\u2699 System","system")]:
            b = tk.Button(tgrp, text=lbl, font=FONT,
                          bg=T["BG3"] if self._theme_name != val.split()[-1].lower() else T["ACCENT"],
                          fg=T["TEXT"],
                          activebackground=T["ACCENT2"],
                          activeforeground=T["TEXT"],
                          relief="flat", cursor="hand2",
                          pady=3, padx=8, borderwidth=0,
                          command=lambda v=val.split()[-1].lower(): self._apply_theme(
                              get_system_theme() if v == "system" else v))
            b.pack(side="left", padx=2)

        self.status_dot = tk.Label(hdr, text="\u25cf",
                                   font=("Segoe UI",13), fg=T["YELLOW"], bg=T["BG"])
        self.status_dot.pack(side="right", padx=(0,2))
        self.status_lbl = tk.Label(hdr, text="Tekshirilmoqda...",
                                   font=FONT, fg=T["TEXT2"], bg=T["BG"])
        self.status_lbl.pack(side="right", padx=(0,8))

        tk.Frame(self, bg=T["BORDER"], height=1).pack(fill="x")

        # ── Scroll frame
        outer  = tk.Frame(self, bg=T["BG"])
        outer.pack(fill="both", expand=True)
        canvas = tk.Canvas(outer, bg=T["BG"], highlightthickness=0)
        scroll = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        self.sf = tk.Frame(canvas, bg=T["BG"])
        win_id  = canvas.create_window((0,0), window=self.sf, anchor="nw")
        def _cfg(e):
            canvas.configure(scrollregion=canvas.bbox("all"))
            canvas.itemconfig(win_id, width=canvas.winfo_width())
        self.sf.bind("<Configure>", _cfg)
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(win_id, width=e.width))
        canvas.bind_all("<MouseWheel>",
            lambda e: canvas.yview_scroll(-1*(e.delta//120), "units"))

        b = self.sf
        P = {"padx": 22}

        # ── 1. TIL
        self._lbl(b, "1 \u2014 Tahlil tili", T, **P)
        lrow = tk.Frame(b, bg=T["BG"])
        lrow.pack(fill="x", padx=22, pady=(4,10))
        self.lang_vars = {}
        for code in ["uz","ru","en"]:
            var = tk.BooleanVar(value=(code=="uz"))
            self.lang_vars[code] = var
            tk.Checkbutton(lrow, text=LANG_LABELS[code], variable=var,
                           bg=T["BG"], fg=T["TEXT"], font=FONT,
                           selectcolor=T["BG2"],
                           activebackground=T["BG"],
                           activeforeground=T["ACCENT"]).pack(side="left", padx=(0,14))
        def sel_all():
            for v in self.lang_vars.values(): v.set(True)
        tk.Button(lrow, text="Barcha 3 tilda", command=sel_all, font=FONT,
                  bg=T["BG3"], fg=T["TEXT"], relief="flat",
                  cursor="hand2", pady=3, padx=10, borderwidth=0).pack(side="left")

        # ── 2. SHABLON
        self._lbl(b, "2 \u2014 Joylashuv shabloni", T, **P)
        trow = tk.Frame(b, bg=T["BG"])
        trow.pack(fill="x", padx=22, pady=(4,10))
        self.layout_var = tk.IntVar(value=2)
        for val, lbl in [(1,"Alohida (1ta)"),(2,"Yonma-yon (2ta)"),
                          (3,"Uchlik (3ta)"),(4,"To'rtlik (4ta)")]:
            tk.Radiobutton(trow, text=lbl, variable=self.layout_var,
                           value=val, bg=T["BG"], fg=T["TEXT"], font=FONT,
                           selectcolor=T["BG2"],
                           activebackground=T["BG"],
                           activeforeground=T["ACCENT"]).pack(side="left", padx=(0,14))

        # ── 3. MODEL
        self._lbl(b, "3 \u2014 Vision model", T, **P)
        mrow = tk.Frame(b, bg=T["BG"])
        mrow.pack(fill="x", padx=22, pady=(4,10))
        self.model_var = tk.StringVar(value="llava:7b")
        for lbl, val in [("llava:7b (tavsiya)","llava:7b"),("moondream (tez)","moondream")]:
            tk.Radiobutton(mrow, text=lbl, variable=self.model_var, value=val,
                           bg=T["BG"], fg=T["TEXT"], font=FONT,
                           selectcolor=T["BG2"],
                           activebackground=T["BG"],
                           activeforeground=T["ACCENT"],
                           command=lambda: setattr(self.agent,"model",self.model_var.get())
                           ).pack(side="left", padx=(0,16))

        # ── 4. GURUHLAR
        self._lbl(b, "4 \u2014 Rasmlar (guruhlarga bo'lib qo'shing)", T, **P)
        self.gframe = tk.Frame(b, bg=T["BG"])
        self.gframe.pack(fill="x", padx=22, pady=(4,4))

        add_b = tk.Button(b, text="+ Guruh qo'shish",
                          command=self._add_group, font=FONT,
                          bg=T["BG3"], fg=T["ACCENT"], relief="flat",
                          cursor="hand2", pady=5, padx=12, borderwidth=0)
        add_b.pack(anchor="w", padx=22, pady=(0,10))

        # ── 5. FAYL NOMI
        self._lbl(b, "5 \u2014 Natija fayli nomi", T, **P)
        self.out_var = tk.StringVar(
            value=f"rasmlar_{datetime.now().strftime('%Y%m%d')}.docx")
        tk.Entry(b, textvariable=self.out_var, font=FONT,
                 bg=T["BG2"], fg=T["TEXT"], insertbackground=T["TEXT"],
                 relief="flat", borderwidth=0,
                 highlightthickness=1,
                 highlightbackground=T["BORDER"],
                 highlightcolor=T["ACCENT"]).pack(fill="x", padx=22, ipady=7, pady=(4,10))

        # ── PROGRESS
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("A.Horizontal.TProgressbar",
                        troughcolor=T["BG2"], background=T["ACCENT"],
                        bordercolor=T["BG2"],
                        lightcolor=T["ACCENT"], darkcolor=T["ACCENT2"])
        self.prog = ttk.Progressbar(b, style="A.Horizontal.TProgressbar",
                                    mode="determinate")
        self.prog.pack(fill="x", padx=22, pady=(0,8))

        # ── RUN
        self.run_btn = tk.Button(b, text="   Ishga tushirish",
                                 command=self._run,
                                 font=("Segoe UI",11,"bold"),
                                 bg=T["ACCENT"], fg=T["TEXT"],
                                 activebackground=T["ACCENT2"],
                                 activeforeground=T["TEXT"],
                                 relief="flat", cursor="hand2",
                                 pady=10, borderwidth=0)
        self.run_btn.pack(fill="x", padx=22, pady=(0,10))
        self.run_btn.bind("<Enter>", lambda e: self.run_btn.config(bg=T["ACCENT2"]))
        self.run_btn.bind("<Leave>", lambda e: self.run_btn.config(bg=T["ACCENT"]))

        # ── LOG
        self._lbl(b, "Log", T, **P)
        self.log_box = scrolledtext.ScrolledText(
            b, bg=T["BG2"], fg=T["TEXT2"], font=("Consolas",9),
            relief="flat", borderwidth=0,
            highlightthickness=1,
            highlightbackground=T["BORDER"],
            highlightcolor=T["ACCENT"],
            height=8, wrap="word",
            insertbackground=T["TEXT"], state="disabled")
        self.log_box.pack(fill="x", padx=22, pady=(4,18))
        self.log_box.tag_config("ok",    foreground=T["GREEN"])
        self.log_box.tag_config("warn",  foreground=T["YELLOW"])
        self.log_box.tag_config("error", foreground=T["RED"])
        self.log_box.tag_config("info",  foreground=T["TEXT2"])

    def _lbl(self, parent, text, T, **kw):
        tk.Label(parent, text=text, font=("Segoe UI",10,"bold"),
                 fg=T["TEXT2"], bg=T["BG"]).pack(anchor="w", **kw)

    def _add_group(self):
        T   = self.T
        idx = len(self.groups_list) + 1
        gw  = GroupWidget(self.gframe, idx, T,
                          on_delete=lambda: self._del_group(gw),
                          pady=4)
        gw.pack(fill="x", pady=(0,8))
        self.groups_list.append(gw)

    def _del_group(self, gw):
        if len(self.groups_list) <= 1:
            messagebox.showinfo("", "Kamida 1 ta guruh kerak.")
            return
        self.groups_list.remove(gw)
        gw.destroy()

    def _check_status(self):
        def chk():
            ok, _, has = self.agent.check_ollama()
            self.after(0, lambda: self._upd_status(ok, has))
        threading.Thread(target=chk, daemon=True).start()

    def _upd_status(self, ok, has):
        T = self.T
        if not ok:
            self.status_dot.config(fg=T["RED"])
            self.status_lbl.config(text="Ollama ishlamayapti — 'ollama serve'")
        elif not has:
            self.status_dot.config(fg=T["YELLOW"])
            self.status_lbl.config(text=f"Model yo'q — ollama pull {self.model_var.get()}")
        else:
            self.status_dot.config(fg=T["GREEN"])
            self.status_lbl.config(text="Tayyor")

    def _log(self, msg, tag="info"):
        self.log_box.config(state="normal")
        self.log_box.insert("end", msg + "\n", tag)
        self.log_box.see("end")
        self.log_box.config(state="disabled")

    def _set_prog(self, v):
        self.prog["value"] = v * 100

    def _run(self):
        if self.running: return
        langs = [c for c, v in self.lang_vars.items() if v.get()]
        if not langs:
            messagebox.showwarning("Til yo'q", "Kamida 1 ta til tanlang.")
            return
        raw = [{"topic": gw.topic_var.get().strip(), "images": gw.images[:]}
               for gw in self.groups_list if gw.images]
        if not raw:
            messagebox.showwarning("Rasm yo'q", "Kamida 1 ta guruhga rasm qo'shing.")
            return

        out = self.out_var.get().strip() or \
              f"rasmlar_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
        if not out.endswith(".docx"): out += ".docx"

        ok, _, _ = self.agent.check_ollama()
        if not ok:
            if not messagebox.askyesno("Ollama yo'q",
                "Ollama topilmadi.\nRasm nomini fayldan oladi.\nDavom etilsinmi?"):
                return

        self.running = True
        self.agent.model = self.model_var.get()
        layout = self.layout_var.get()
        self.run_btn.config(text="  Jarayon...", bg=self.T["BG3"])
        self.log_box.config(state="normal")
        self.log_box.delete("1.0","end")
        self.log_box.config(state="disabled")
        self.prog["value"] = 0

        def worker():
            total = sum(len(g["images"]) for g in raw)
            self._log(f"Jami {total} ta rasm, {len(raw)} ta guruh", "info")
            groups_data = []
            for g in raw:
                names = {lang: [] for lang in langs}
                for img in g["images"]:
                    self._log(f"  [{Path(img).name}]...", "info")
                    for lang in langs:
                        nm = self.agent.get_name(
                            img, lang,
                            log_fn=lambda m, t: self.after(
                                0, lambda msg=m, tag=t: self._log(msg, tag)))
                        names[lang].append(nm)
                        self._log(f"    [{lang.upper()}] {nm}", "ok")
                groups_data.append({"topic": g["topic"],
                                    "images": g["images"],
                                    "names": names})
            try:
                out_path = Path("output") / out
                build_word(
                    groups_data, out_path, langs, layout,
                    log_fn=lambda m, t="info": self.after(
                        0, lambda msg=m, tag=t: self._log(msg, tag)),
                    progress_fn=lambda v: self.after(
                        0, lambda val=v: self._set_prog(val)))
                self.after(0, lambda: self._done(str(out_path.resolve())))
            except Exception as e:
                self.after(0, lambda: self._log(f"XATO: {e}", "error"))
                self.after(0, self._reset)

        threading.Thread(target=worker, daemon=True).start()

    def _done(self, path):
        self.running = False
        self._set_prog(1.0)
        self.run_btn.config(text="   Ishga tushirish", bg=self.T["ACCENT"])
        if messagebox.askyesno("Tayyor!", f"Saqlandi:\n{path}\n\nOchilsinmi?"):
            try: os.startfile(path)
            except: subprocess.run(["xdg-open", path])

    def _reset(self):
        self.running = False
        self.run_btn.config(text="   Ishga tushirish", bg=self.T["ACCENT"])


if __name__ == "__main__":
    if not HAS_PIL:
        import subprocess, sys
        subprocess.run([sys.executable,"-m","pip","install","pillow"], check=True)
    App().mainloop()