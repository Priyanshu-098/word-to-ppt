# Word to PowerPoint Converter

A Python script that reads content from a `.docx` Word file and generates a beautifully styled `.pptx` PowerPoint presentation — complete with slide transitions, custom colours, accent bars, table support, and a closing "Thank You" slide.

---

## Features

- 📄 **Parses Word document structure** — headings become slide titles; normal text becomes bullet points
- 🔲 **Table support** — Word tables are rendered as styled table slides with highlighted header rows
- **Bold text detection** — bold paragraphs are emphasised with a leading arrow marker
- 🎨 **Custom styling** — dark navy title slide, light content slides, accent bar on the left, underline below each slide title
- 🔢 **Slide numbers** — displayed in the bottom-right corner of every content slide
- 🎬 **Slide transitions** — 20 transition types injected directly into OOXML (since `python-pptx` doesn't natively support them)
- 🙏 **Thank You slide** — automatically appended at the end
- ⚙️ **Configurable** — colours, fonts, sizes, and transition settings are all controlled from a single `CONFIG` dictionary at the top of the script

---

## Installation

```bash
# 1. Clone the repository
git clone https://github.com/Priyanshu-098/word-to-ppt.git
cd word-to-ppt

# 2. Install dependencies
pip install -r requirements.txt
```

---

## Usage

### Basic usage (output file is named after the input file)
```bash
python word_to_ppt.py my_document.docx
# → my_document.pptx
```

### Specify a custom output filename
```bash
python word_to_ppt.py my_document.docx my_presentation.pptx
```

### Example output
```
📖  Reading Word document: report.docx
✅  Found 5 content section(s)

🎨  Building PowerPoint presentation…
  🎨  Adding title slide…
  📝  Adding content slide: 'Introduction' (3 points)
  📝  Adding content slide: 'Key Features' (5 points)
  📊  Adding table slide: 'Comparison'
  📝  Adding content slide: 'Conclusion' (2 points)
  🙏  Adding Thank You slide…

✅  Saved 7 slides → report.pptx
```

---

## Word File Formatting Tips

Format your Word document using built-in styles for the best results:

| Word Element | Becomes in PowerPoint |
|---|---|
| **Heading 1 / Heading 2 / Heading 3** | Slide title (new slide) |
| **Normal text** | Bullet point on the current slide |
| **Bold text** | Emphasised bullet point (prefixed with ➤) |
| **Table** | Dedicated table slide (first cell used as title) |
| **Blank line** | Ignored |

### Example Word document layout
```
[Heading 1]  Introduction
[Normal]     Our company was founded in 2020.
[Normal]     We serve 10,000+ customers worldwide.

[Heading 1]  Our Products
[Normal]     Product A — Web Application
[Normal]     Product B — Mobile App
[Bold]       Award-winning design

[Table]      Feature | Basic | Pro
             Storage | 10 GB | 100 GB
             Users   | 1     | Unlimited

[Heading 1]  Conclusion
[Normal]     Thank you for your attention.
```

The first heading becomes the title slide. All subsequent headings become individual content slides.

---

## Available Transitions

| Transition | Effect |
|---|---|
| `fade` | Smooth fade-in |
| `push` | Pushes the previous slide out |
| `wipe` | Wipes across the screen |
| `split` | Splits open from the centre |
| `cut` | Instant cut (no animation) |
| `cover` | New slide covers the old one |
| `uncover` | Old slide uncovers the new one |
| `strips` | Diagonal strip effect |
| `blinds` | Venetian blinds effect |
| `checker` | Checkerboard pattern |
| `dissolve` | Dissolves pixel-by-pixel |
| `comb` | Comb-like reveal |
| `newsflash` | Zoom-in flash effect |
| `randomBar` | Random bar wipe |
| `circle` | Circle wipe |
| `diamond` | Diamond shape reveal |
| `plus` | Plus-sign shape reveal |
| `wedge` | Wedge shape reveal |
| `wheel` | Spinning wheel effect |
| `random` | Random transition each time |

---

## Configuration

Open `word_to_ppt.py` and edit the `CONFIG` dictionary near the top of the file:

```python
CONFIG = {
    # Colours (RGBColor values)
    "title_bg_color":    RGBColor(0x0D, 0x1B, 0x2A),  # dark navy
    "content_bg_color":  RGBColor(0xF4, 0xF6, 0xF8),  # near-white
    "accent_color":      RGBColor(0x00, 0xB4, 0xD8),  # bright cyan

    # Fonts
    "title_font": "Calibri",
    "body_font":  "Calibri",

    # Transitions
    # Set to a specific transition name, or "varied" to cycle through them
    "transition_mode":         "varied",
    "transition_duration":     700,   # milliseconds
    "transition_advance_time": None,  # None = click; integer (ms) = auto-advance
}
```

### Use a single transition for all slides
```python
"transition_mode": "fade"
```

### Auto-advance slides every 5 seconds
```python
"transition_advance_time": 5000
```

---

## Project Structure

```
word-to-ppt/
├── word_to_ppt.py   # Main conversion script
├── requirements.txt # Python dependencies
└── README.md        # This file
```

---

## License

MIT License — free to use, modify, and distribute.
