# LocalConvert

A file converter that runs entirely on your own computer. Nothing gets uploaded.

It converts documents, spreadsheets, slides, Publisher (.pub) files, PDFs, images, audio, video and e-books. The script doesn't do the converting itself. It hands each file to a free program installed on your machine, such as LibreOffice or FFmpeg.

## Setup (Windows)

1. Install the programs it uses. Run these in PowerShell:

   ```powershell
   winget install -e --id TheDocumentFoundation.LibreOffice
   winget install -e --id Gyan.FFmpeg
   ```

   Optional:

   ```powershell
   winget install -e --id calibre.calibre # for e-books
   ```

   ```powershell
   winget install -e --id JohnMacFarlane.Pandoc # for Markdown
   ```

2. Open `localconvert.pyw`, click **What's missing?** at the bottom right, then **Install Python libraries**. Reopen the app when it finishes.

3. Click **Add to desktop & Start menu** at the bottom right. To pin it, right-click the LocalConvert icon in the taskbar and choose **Pin to taskbar**.

   Keep this folder (with `localconvert.ico`) where it is. If you move it, open `localconvert.pyw` from the new spot and click the button again.

## Use

**Window GUI:** double-click `localconvert.pyw`. Add or drag in files, pick a format, and click Convert. Results are saved next to the originals unless you choose a folder.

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
