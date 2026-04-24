<div align="center">

<img src="icon.png" width="120" alt="Rasm Word Agent"/>

# Rasm → Word Agent

**Rasmlarni AI yordamida tahlil qilib, avtomatik Word hujjat yaratuvchi lokal dastur**

[![Download EXE](https://img.shields.io/badge/⬇%20Yuklab%20olish-RasmWordAgent.exe-2563EB?style=for-the-badge&logo=windows&logoColor=white)](https://github.com/Saidmurodjon/image-word-agent/releases/latest/download/RasmWordAgent.exe)
[![Release](https://img.shields.io/github/v/release/Saidmurodjon/image-word-agent?style=for-the-badge&color=22C55E)](https://github.com/Saidmurodjon/image-word-agent/releases)
[![License](https://img.shields.io/badge/litsenziya-MIT-8B8FA8?style=for-the-badge)](LICENSE)

> ✅ Python o'rnatish **shart emas** — faqat yuklab ishga tushiring  
> ✅ 100% lokal — internet talab etmaydi  
> ✅ Windows 10/11

</div>

---
---

## ✨ Xususiyatlar

- 📁 **Papka yoki alohida rasmlar** tanlash
- 🤖 **LLaVA / Moondream** — lokal vision model (Ollama orqali)
- 🌍 **Ko'p til**: O'zbek / Русский / English — yoki 3 tasi birga
- 📐 **Joylashuv shabloni**: 1ta, 2ta, 3ta, 4ta rasm qatorda
- 📏 **Yonma-yon rasmlar** — avtomatik bir xil balandlik
- 📝 **Word formati**: Times New Roman 14, A4, rasm nomi tagida
- 🎨 **Tema**: White / Dark / System

---

## 🖥️ Talab qilinadigan dasturlar

| Dastur | Versiya | Havola |
|--------|---------|--------|
| Python | 3.8+ | [python.org](https://python.org) |
| Ollama | latest | [ollama.ai](https://ollama.ai) |

---

## ⚙️ O'rnatish

### 1. Reponi yuklab oling
```bash
git clone https://github.com/USERNAME/image-word-agent.git
cd image-word-agent
```

### 2. Kutubxonalarni o'rnating
```bash
pip install python-docx requests pillow
```

### 3. Ollama o'rnating
```bash
# Linux / Mac
curl -fsSL https://ollama.ai/install.sh | sh

# Windows — ollama.ai saytidan .exe yuklab o'rnating
```

### 4. Vision modelni yuklab oling (bir marta)
```bash
# Tavsiya (sifatli, 4.5 GB)
ollama pull llava:7b

# Yoki yengil versiya (tez, 1.8 GB)
ollama pull moondream
```

---

## 🚀 Ishlatish

### Grafik interfeys (UI)
```bash
# 1. Ollama serverni ishga tushiring (alohida terminalda)
ollama serve

# 2. UI ni ishga tushiring
python ui.py
```

### Buyruq satri (CLI)
```bash
# Papkadagi barcha rasmlar
python agent.py C:/Users/siz/Photos/

# Alohida fayllar
python agent.py rasm1.jpg rasm2.png

# Natija faylini nomlash
python agent.py /path/to/images/ --output hisobot.docx

# Model tanlash
python agent.py /path/ --model moondream
```

---

## 🖥️ UI Ko'rinishi

![Rasm → Word Agent](image.png)