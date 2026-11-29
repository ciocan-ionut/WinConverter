# WinConverter

[![Tests](https://github.com/ciocan-ionut/WinConverter/actions/workflows/tests.yml/badge.svg)](https://github.com/ciocan-ionut/WinConverter/actions/workflows/tests.yml)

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
| Images | png, jpg, jpeg, jfif, webp, bmp, gif, tif, tiff, ico, heic, heif, avif | png, jpg, webp, bmp, gif, tiff, ico, avif, pdf | [Pillow](https://python-pillow.org) |
| Audio | mp3, wav, flac, ogg, m4a, aac, wma, opus, aiff | mp3, wav, flac, ogg, m4a, opus | [FFmpeg](https://ffmpeg.org) |
| Video | mp4, mkv, avi, mov, webm, wmv, flv, m4v, 3gp, mpg, mpeg, ts | mp4, mkv, webm, avi, mov, gif, mp3/wav/m4a (audio only) | FFmpeg |
| PDF | pdf | png, jpg (one image per page), txt | [pypdfium2](https://github.com/pypdfium2-team/pypdfium2) |
| Word | docx, doc, odt, rtf | pdf, docx, doc, odt, rtf, txt, html, xps\* | Microsoft Word or [LibreOffice](https://www.libreoffice.org) |
| Excel | xlsx, xlsm, xls, ods, csv, tsv | pdf, xlsx, xlsm\*, xls, ods, csv, tsv\*, xps\* | Microsoft Excel or LibreOffice |
| PowerPoint | pptx, ppt, ppsx, odp | pdf, pptx, ppt, ppsx\*, odp, png/jpg\* (one image per slide), xps\* | Microsoft PowerPoint or LibreOffice |
| Data | csv, tsv, json, yaml, yml | json, yaml, csv, tsv | Python, [PyYAML](https://pyyaml.org) |
| Text | md, markdown, txt | html, pdf, docx | [Markdown](https://python-markdown.github.io), Word or LibreOffice for pdf/docx |

\* Microsoft Office only.

Document conversions use Microsoft Office if you have it, and the free LibreOffice otherwise. If Office fails
on a file, LibreOffice gets a second try. If an engine is missing, only the conversions that need it are left
out of the menu.

Password-protected documents and PDFs are detected and rejected right away with a clear message (convert an
unprotected copy instead).

**Video tip:** converting between MKV, MP4 and MOV copies the video
and audio as they are instead of re-encoding, so it takes seconds and loses no quality. If the codecs don't
fit the new container, it falls back to a normal re-encode automatically.


## Install

1. Download this repository (**Code → Download ZIP**) and extract it somewhere.
2. Double-click **`install.bat`**.
   - If Python, FFmpeg or an office suite is missing, it offers to install them with `winget`
     (LibreOffice is offered only when Microsoft Office isn't installed).
   - If Windows shows a SmartScreen warning, choose *More info → Run anyway* (the script is plain text: read it first if you like).
3. Done. On Windows 11 the entry is under **Show more options** (or **Shift + right-click**).

**Requirements:** Windows 10/11, Python 3.9+ (from python.org or winget; the Microsoft Store version can't
add right-click menu entries), optionally FFmpeg and Microsoft Office or LibreOffice.

To uninstall, run **`uninstall.bat`**. It removes the menu entries and `%LOCALAPPDATA%\WinConverter`.

## Notifications

When a conversion finishes you get a Windows notification; click it to open the folder.
If notifications are turned off in Windows, successful conversions are silent (the file just appears)
and errors are shown in a dialog box.

A log of every conversion is kept in `%LOCALAPPDATA%\WinConverter\log.txt`.

## Adding a format

Everything lives in [`winconverter.py`](winconverter.py):

1. Add the extension to the matching `*_IN` list (input) and/or `*_OUT` list (output). The `CONVERSIONS`
   table links those lists to an engine and a converter function; one extension can appear in several rows.
2. If it's a new **output** format, tell the converter how to write it:
   - images: a branch in `convert_image`
   - audio/video: an entry in `AUDIO_ARGS` / `VIDEO_ARGS` (FFmpeg arguments)
   - Office: an entry in `WORD_FMT` / `EXCEL_FMT` / `PPT_FMT` (the Office `SaveAs` format code)
   - data/text: a branch in `convert_data` / `convert_text`
3. If it's a new **input** format, add a small sample file of it to [`tests/samples`](tests/samples)
   (e.g. `tests/samples/sample.psd`). The test fails if a format in the menu has no sample.
4. Run `python tests\smoke_test.py psd` to test just your format, then `python tests\smoke_test.py`
   to check every conversion.
5. Run `install.bat` again to update the menu.

## How it works

`install.py` adds a cascading menu for each supported extension under
`HKCU\Software\Classes\SystemFileAssociations\.<ext>\shell\WinConverter`. Each item runs
`pythonw winconverter.py <format> "<file>"`. Images go through Pillow, audio and video through FFmpeg,
PDFs through pypdfium2, and documents through Office (COM automation, invisible and read-only on the
source file, with macros disabled) or LibreOffice (headless, with its own private profile). If Office or
LibreOffice hangs on a hidden dialog, it is closed after 5 minutes and you get an error. Office files are converted one at a time and at most 2 audio/video files at once, so
selecting many files doesn't freeze the PC.

## Contributing

Issues and pull requests are welcome, especially new formats. Please run `tests\smoke_test.py` before
opening a PR. The same test also runs automatically on every pull request (Python 3.9 and 3.13, with
LibreOffice; Office-only conversions can only be tested locally).

## License

[MIT](LICENSE)
