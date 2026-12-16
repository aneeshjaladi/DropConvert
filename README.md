# DropConvert

A small floating circle that lives on top of your screen. **Drag a file onto it, options fan out around it, drop the file on one, and the converted (or compressed) copy appears next to the original.**

No windows, no menus, no uploading anything. Everything runs on your own PC.

---

## How to use

1. **Start it** by double-clicking `DropConvert.vbs` (it runs silently, no console window).
   It also starts automatically when you log in to Windows.
2. A purple circle with a down-arrow appears near the bottom-right of your screen.
3. **Drag any supported file over the circle.** Five round options appear around it.
4. **Hover** over the option you want. It lights up and grows slightly.
5. **Drop the file.** The center circle shows progress:
   - orange with a spinner: working
   - green with a check mark: done
   - green with a number like **-68%**: done (compression, shows how much smaller)
   - red with a cross: failed (see "Troubleshooting")
6. The new file is saved in the **same folder** as the original. The original is never changed or overwritten.

You can drop **several files at once**. They are all processed with the chosen option.

**Moving it:** click and drag the circle itself (when it is not expanded).
**Quitting it:** right-click the circle and choose *Quit DropConvert*.

---

## The five options

| Option | What it does |
|---|---|
| **PNG** | Converts an image to PNG |
| **JPG** | Converts an image to JPG |
| **PDF** | Converts an image or a Word document to PDF |
| **WORD** | Converts a PDF to an editable Word (.docx) file |
| **COMPRESS** | Makes a PNG, JPG, PDF or Word (.docx) file smaller |

### What can be dropped where

| You drop... | PNG | JPG | PDF | WORD | COMPRESS |
|---|:-:|:-:|:-:|:-:|:-:|
| Image (PNG, JPG, WEBP, BMP, GIF, TIFF, ICO) | yes | yes | yes | no | PNG and JPG only |
| Word file (.docx) | no | no | yes | no | yes |
| Other Word-type file (.doc, .rtf, .odt, .txt) | no | no | yes | yes (to .docx) | no |
| PDF | no | no | no | yes | yes |

Dropping a file on an option that doesn't make sense for it (for example a PDF on PNG) simply gives a red cross. Nothing is created.

Converting a file to the format it already is (for example PNG to PNG) also gives a red cross.

---

## Output file names

- **Convert:** same name, new extension. `photo.png` becomes `photo.jpg`.
- **Compress:** `report.pdf` becomes `report (compressed).pdf`.
- If a file with that name already exists, a number is added, like `photo (1).jpg`. Nothing is ever overwritten.

---

## How compression works

There is no fixed target. The same settings are applied to every file, so how much you save depends on what is inside it. The more of the file that is large pictures, the more it shrinks.

| Type | What happens | Typical saving |
|---|---|---|
| **JPG** | Re-saved at quality 72 with optimized encoding. Images over 2560 px on the long side are shrunk first. | 50-75% for phone photos. Little or none for already-small files. |
| **PNG** | Colors reduced to 256 (palette) and the file is optimized. Images over 2560 px are shrunk first. Slightly lossy. | 50-80% for screenshots and graphics. |
| **PDF** | Images inside are downsampled to about 110 DPI and re-encoded at JPEG quality 60. Unused data is removed. | 60-95% for scans or photo-heavy PDFs. Often 0-20% for text-only PDFs. |
| **Word (.docx)** | A .docx is a zip file. Pictures inside over 1600 px are shrunk and re-encoded, then everything is re-zipped at maximum compression. Text and formatting are untouched. | 50-90% with pictures. Almost nothing for text-only documents. |

If the result would not be smaller than the original, the new file is deleted and you get a red cross ("already as small as it gets").

The percentages above are estimates from how the methods work. Real results vary by file.

Compression is slightly lossy for JPG, PNG and PDF images. It is usually invisible at normal size, but you may notice it if you zoom in a lot or print large.

---

## Notes on specific conversions

- **PDF to Word** works well for PDFs that contain real text. **Scanned or image-only PDFs** come out essentially empty because that would need text recognition (OCR), which is not included.
- **Word to PDF** uses the Microsoft Word installed on your PC, so the PDF looks exactly like the document does in Word. The first conversion can take a few seconds while Word starts in the background.
- **Image to JPG or PDF:** transparency is replaced with a solid background, because those formats do not support it.
- **Frosted-glass look:** when you start dragging, the app takes a snapshot of the screen behind the circles to blur it. This is why there is a very short pause the first time the circles open.

---

## Requirements

- Windows 10 or 11
- Python 3.13 (already installed on this PC)
- Microsoft Word (only for Word to PDF)
- Python packages: `Pillow`, `tkinterdnd2`, `imageio-ffmpeg`, `pdf2docx`

To install the packages on another PC:

```
pip install pillow tkinterdnd2 imageio-ffmpeg pdf2docx
```

---

## Files in this folder

| File | Purpose |
|---|---|
| `dropconvert.py` | The whole app: the floating circle UI and all the conversion and compression code |
| `DropConvert.vbs` | Silent launcher (starts the app with no console window) |
| `README.md` | This file |

The auto-start shortcut lives in your Windows Startup folder:
`%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\DropConvert.lnk`

---

## Settings you can change

All of these are near the top of `dropconvert.py`, or in the `compress()` function.

| What | Where | Default |
|---|---|---|
| Which options appear, their order and position | `TILES` list (name, output type, color, angle in degrees) | PNG, JPG, PDF, WORD, COMPRESS |
| Distance of options from the center | `RING` | 92 |
| Size of the circles | `MAIN_R`, `TILE_R` | 30, 30 |
| Animation speed | `OPEN_MS`, `HOVER_MS` | 180 ms, 120 ms |
| Compression strength | in `compress()`: JPEG quality, PDF target DPI, size caps | 72, 110 DPI, 2560 px / 1600 px |

After editing, quit the circle (right-click, Quit) and start it again with `DropConvert.vbs`.

---

## Troubleshooting

**The circle shows a red cross.** The file type does not work with that option (see the table above), the file is already in that format, or compression could not make it smaller.

**Nothing happens when I drag a file over the circle.** Make sure the app is running (look for the circle). If not, start `DropConvert.vbs`. If you dragged from inside a program that runs as administrator, Windows blocks the drop. Drag from a normal Explorer window instead.

**The circle is gone.** It may have been moved off-screen or quit. Start `DropConvert.vbs` again.

**Word to PDF is slow or fails.** Close any Word documents that are open and waiting on a dialog box, then try again.

**Stop it starting with Windows.** Delete `DropConvert.lnk` from the Startup folder (path above).
