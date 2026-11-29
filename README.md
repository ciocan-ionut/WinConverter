# WinConverter

**Convert files from the Windows right-click menu, 100% offline.**

Right-click a file → **Convert to** → pick a format. The converted file appears right next to the original.

```
photo.heic   →  right-click  →  Convert to → JPG   →  photo.jpg
lecture.mp4  →  right-click  →  Convert to → MP3   →  lecture.mp3
report.docx  →  right-click  →  Convert to → PDF   →  report.pdf
```

## Features

- Works entirely on your PC
- Never overwrites: if `photo.jpg` already exists, you get `photo (1).jpg`
- Select several files and convert them all at once
- No admin rights needed; installs only for your user account
- Small and customizable: one Python file, and you add a format by editing a list

## Supported formats

| Category | From | To | Engine |
|---|---|---|---|
| Images | png, jpg, jpeg, webp, bmp, gif, tif, tiff, ico, heic, heif, avif | png, jpg, webp, bmp, gif, tiff, ico, avif, pdf | [Pillow](https://python-pillow.org) |
| Audio | mp3, wav, flac, ogg, m4a, aac, wma, opus, aiff | mp3, wav, flac, ogg, m4a, opus | [FFmpeg](https://ffmpeg.org) |
| Video | mp4, mkv, avi, mov, webm, wmv, flv, m4v, 3gp, mpg, mpeg, ts | mp4, mkv, webm, avi, mov, gif, mp3/wav/m4a (audio only) | FFmpeg |
| Word | docx, doc, odt, rtf | pdf, docx, doc, odt, rtf, txt, html | Microsoft Word |
| Excel | xlsx, xls, ods, csv | pdf, xlsx, xls, ods, csv | Microsoft Excel |
| PowerPoint | pptx, ppt, odp | pdf, pptx, ppt, odp, png (one image per slide) | Microsoft PowerPoint |

Document conversions use your installed Microsoft Office. If Office (or FFmpeg) isn't installed, those
categories are simply left out of the menu.

## Install

1. Download this repository (**Code → Download ZIP**) and extract it somewhere.
2. Double-click **`install.bat`**.
   - If Python or FFmpeg is missing, it offers to install them with `winget`.
   - If Windows shows a SmartScreen warning, choose *More info → Run anyway* (the script is plain text: read it first if you like).
3. Done. On Windows 11 the entry is under **Show more options** (or **Shift + right-click**).

**Requirements:** Windows 10/11, Python 3.9+, optionally FFmpeg and Microsoft Office.

To uninstall, run **`uninstall.bat`**. It removes the menu entries and `%LOCALAPPDATA%\WinConverter`.

## Notifications

When a conversion finishes you get a Windows notification; click it to open the folder.
If notifications are turned off in Windows, successful conversions are silent (the file just appears)
and errors are shown in a dialog box.

A log of every conversion is kept in `%LOCALAPPDATA%\WinConverter\log.txt`.

## Adding a format

Everything lives in [`winconverter.py`](winconverter.py):

1. Add the extension to the matching `*_IN` list (input) and/or `*_OUT` list (output).
2. If it's a new **output** format, tell the converter how to write it:
   - images: a branch in `convert_image`
   - audio/video: an entry in `AUDIO_ARGS` / `VIDEO_ARGS` (FFmpeg arguments)
   - Office: an entry in `WORD_FMT` / `EXCEL_FMT` / `PPT_FMT` (the Office `SaveAs` format code)
3. Run `python tests\smoke_test.py` to check every conversion.
4. Run `install.bat` again to update the menu.

## How it works

`install.py` adds a cascading menu for each supported extension under
`HKCU\Software\Classes\SystemFileAssociations\.<ext>\shell\WinConverter`. Each item runs
`pythonw winconverter.py <format> "<file>"`. Images go through Pillow, audio and video through FFmpeg,
and documents through Office (COM automation, invisible and read-only on the source file).

## Contributing

Issues and pull requests are welcome, especially new formats. Please run `tests\smoke_test.py` before
opening a PR.

## License

[MIT](LICENSE)
