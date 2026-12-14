# DocReplacer

Find and replace a phrase across a whole folder of Word documents in one go, swap the logo in every page header, and merge the result into a single PDF that is easy to print.

DocReplacer never edits your files in place. It makes a new copy of the folder, changes the copy, checks it, and zips it.

## What it does

- **Replaces a phrase everywhere.** Every `.docx` in the folder and its subfolders: body text, tables, headers, footers and file names. Matching ignores case, and a match written in ALL CAPS or lowercase keeps that style, so `ACME`, `Acme` and `acme` become `GLOBEX`, `Globex` and `globex`.
- **Keeps formatting.** A phrase split across bold, italic or coloured runs is replaced without touching the text around it.
- **Replaces header images.** Pick an image (PNG, JPG, BMP or PDF) and every picture in the page headers, usually a logo, is swapped for it.
- **Does many copies at once.** Paste a list of replacements, one per line, and DocReplacer makes one finished copy per line. Drop a folder of images and each one is matched to its row by file name.
- **Merges to one PDF.** Turn any folder or ZIP of Word, Excel, PowerPoint, image and PDF files into one bookmarked PDF, ready to print. Office files are converted in parallel and cached, so a second run takes seconds.
- **Checks its work.** After replacing, it scans every copy and tells you if the old phrase is still anywhere (for example inside a text box).

## Example

You have a folder of templates written for "Acme Ltd" and need the same set for three other companies, each with its own logo:

1. Choose the folder.
2. Type `Acme Ltd` as the text to find.
3. On the Batch page, paste `Globex Corp`, `Initech` and `Umbrella Co`, and drop their logos.
4. Press **Prepare all**. You get three folders, three ZIPs and, if you like, three print-ready PDFs.

## Desktop app (Windows)

Requires Windows 10 or 11, Python 3.12+, the Edge WebView2 runtime (included with Windows 11), and Microsoft Office for PDF merging.

```powershell
py -m pip install -r requirements.txt
pyw docreplacer.py
```

## Command line (Windows, macOS, Linux)

Find and replace works everywhere Python runs. PDF merging still needs Windows with Office.

```bash
pip install python-docx
python docreplacer_cli.py "Templates/Acme" --find "Acme Ltd" --replace "Globex Corp" "Initech"
python docreplacer_cli.py "Templates/Acme" --find "Acme Ltd" --replace-file names.txt --header-image logo.png
```

## Limits

- Only `.docx` files are edited. Old `.doc` files and other formats are copied as they are.
- Text inside text boxes, shapes and WordArt is not replaced. The leftover check points these out.
- Header image replacement swaps every picture in the header, so a header with several pictures gets the same image in each.

## Tests

```bash
python -m unittest -v test_docreplacer
```

## License

MIT. See [LICENSE](LICENSE).
