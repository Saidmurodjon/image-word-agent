#!/usr/bin/env python3
"""
Image Analysis Agent — Local LLM + Word Document Generator
Format: portrait, Times New Roman 14, "N-rasm. Rasm nomi" only
"""

import os, sys, json, base64, argparse, requests, re, time
from pathlib import Path
from datetime import datetime
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

OLLAMA_URL   = "http://localhost:11434"
VISION_MODEL = "llava:7b"
FALLBACK_MODEL = "moondream"
SUPPORTED_EXTENSIONS = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".webp", ".tiff"}

CAPTION_PROMPT = """Look at this image carefully. Reply ONLY with JSON, nothing else:
{"name": "short descriptive name in Uzbek, 3-6 words"}"""


class OllamaVisionAgent:
    def __init__(self, model=VISION_MODEL):
        self.model = model
        self.base_url = OLLAMA_URL
        self._check_connection()

    def _check_connection(self):
        try:
            r = requests.get(f"{self.base_url}/api/tags", timeout=5)
            if r.status_code == 200:
                models = [m["name"] for m in r.json().get("models", [])]
                print(f"Ollama ulandi. Modellar: {', '.join(models) or 'yoq'}")
                if not any(self.model.split(":")[0] in m for m in models):
                    print(f"'{self.model}' topilmadi.")
                    if any(FALLBACK_MODEL in m for m in models):
                        self.model = FALLBACK_MODEL
                    else:
                        print(f"Iltimos: ollama pull {VISION_MODEL}")
        except requests.exceptions.ConnectionError:
            print("XATO: Ollama server ishlamayapti! 'ollama serve' buyrug'ini ishlating.")
            sys.exit(1)

    def get_image_name(self, image_path: Path) -> str:
        with open(image_path, "rb") as f:
            img_data = base64.b64encode(f.read()).decode()

        payload = {
            "model": self.model,
            "prompt": CAPTION_PROMPT,
            "images": [img_data],
            "stream": False,
            "options": {"temperature": 0.2, "num_predict": 64, "num_ctx": 1024}
        }
        print(f"   {image_path.name}...", end="", flush=True)
        t = time.time()
        try:
            r = requests.post(f"{self.base_url}/api/generate", json=payload, timeout=90)
            print(f" {time.time()-t:.1f}s")
            if r.status_code == 200:
                text = r.json().get("response", "")
                m = re.search(r'\{[^{}]*\}', text, re.DOTALL)
                if m:
                    return json.loads(m.group()).get("name", self._file_name(image_path))
        except Exception as e:
            print(f" xato: {e}")
        return self._file_name(image_path)

    def _file_name(self, p: Path) -> str:
        return p.stem.replace("_", " ").replace("-", " ").title()


class WordDocumentBuilder:
    def __init__(self, output_path: Path):
        self.output_path = output_path
        self.doc = Document()
        self._setup_page()

    def _setup_page(self):
        sec = self.doc.sections[0]
        sec.page_width    = Cm(21)
        sec.page_height   = Cm(29.7)
        sec.left_margin   = Cm(2)
        sec.right_margin  = Cm(2)
        sec.top_margin    = Cm(2)
        sec.bottom_margin = Cm(2)
        style = self.doc.styles['Normal']
        style.font.name = 'Times New Roman'
        style.font.size = Pt(14)

    def add_image_entry(self, index: int, image_path: Path, name: str):
        # Rasm
        p_img = self.doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(0)
        p_img.paragraph_format.space_after  = Pt(4)
        run = p_img.add_run()
        try:
            run.add_picture(str(image_path), width=Inches(6.69))
        except Exception:
            p_img.clear()
            p_img.add_run(f"[Rasm yuklanmadi: {image_path.name}]")

        # Caption
        p_cap = self.doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_before = Pt(0)
        p_cap.paragraph_format.space_after  = Pt(16)
        r = p_cap.add_run(f"{index}-rasm. {name}")
        r.font.name = 'Times New Roman'
        r.font.size = Pt(14)

    def save(self):
        self.doc.save(self.output_path)
        print(f"\nSaqlandi: {self.output_path}  ({self.output_path.stat().st_size//1024} KB)")


class ImageAnalysisAgent:
    def __init__(self, model=VISION_MODEL):
        self.llm = OllamaVisionAgent(model)

    def get_images(self, source: str) -> list:
        p = Path(source)
        if not p.exists():
            return []
        if p.is_file():
            return [p] if p.suffix.lower() in SUPPORTED_EXTENSIONS else []
        imgs = []
        for ext in SUPPORTED_EXTENSIONS:
            imgs.extend(p.glob(f"*{ext}"))
            imgs.extend(p.glob(f"*{ext.upper()}"))
        return sorted(set(imgs))

    def run(self, sources, output_name=None):
        all_images = []
        for src in sources:
            all_images.extend(self.get_images(src))
        all_images = list(dict.fromkeys(all_images))
        if not all_images:
            print("Rasm topilmadi!")
            return

        Path("output").mkdir(exist_ok=True)
        if not output_name:
            output_name = f"rasmlar_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
        if not output_name.endswith(".docx"):
            output_name += ".docx"

        builder = WordDocumentBuilder(Path("output") / output_name)
        for i, img in enumerate(all_images, 1):
            print(f"[{i}/{len(all_images)}] ", end="")
            name = self.llm.get_image_name(img)
            builder.add_image_entry(i, img, name)
        builder.save()
        return Path("output") / output_name


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("sources", nargs="+")
    parser.add_argument("--output", "-o", default=None)
    parser.add_argument("--model", "-m", default=VISION_MODEL)
    args = parser.parse_args()
    ImageAnalysisAgent(model=args.model).run(args.sources, args.output)

if __name__ == "__main__":
    main()
