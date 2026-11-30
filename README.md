# LocalConvert

A file converter that runs entirely on your own computer. Nothing gets uploaded.

It converts documents, spreadsheets, slides, Publisher (.pub) files, PDFs, images, audio, video and e-books. The script doesn't do the converting itself. It hands each file to a free program installed on your machine, such as LibreOffice or FFmpeg.

## Install (Windows 10 or 11)

1. Press the Windows key, type **PowerShell**, and press Enter.
2. Copy this line (the button at the right end of the box copies it). Right-click inside PowerShell to paste it, then press Enter:

   ```powershell
   irm https://raw.githubusercontent.com/matlois75/LocalConvert/main/install.ps1 | iex
   ```

3. Wait until it says **Done!** It can take several minutes. If Windows asks "Do you want to allow this app to make changes?", click **Yes**. That installs LibreOffice, which is needed for LocalConvert.

LocalConvert then opens, and it has an icon on your desktop and in the Start menu. To pin it, right-click its icon in the taskbar and choose **Pin to taskbar**.

To update, run the same line again. It installs Python, LibreOffice and FFmpeg only if they're missing. You can read [install.ps1](install.ps1) before running it.

Optional extras:

```powershell
winget install -e --id calibre.calibre # for e-books
```

```powershell
winget install -e --id JohnMacFarlane.Pandoc # for Markdown
```

## Use

**Window GUI:** open LocalConvert from its desktop or Start menu icon. Add or drag in files, pick a format, and click Convert. Results are saved next to the originals unless you choose a folder.

**Terminal:**

```powershell
python localconvert.pyw flyer.pub --to pdf
python localconvert.pyw *.heic --to jpg --out converted
python localconvert.pyw scans/*.jpg --to pdf --merge
python localconvert.pyw --list      # every supported conversion
python localconvert.pyw --check     # which programs were found
```

## Note on .pub files

LibreOffice reads Publisher 98 to 2010 files well. Newer or complex layouts can come out with errors, so check the PDF before deleting the original.
