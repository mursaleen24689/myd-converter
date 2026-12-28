# MyD Converter

Batch convert Word documents and Excel workbooks to PDF on Windows. Choose where to save the PDFs, export each visible worksheet separately, or keep a workbook together.

![MyD Converter showing the file queue and PDF settings](preview.png)

## Download

Open **Releases → Latest** on this repository and choose one package.

| File | When to use it |
| --- | --- |
| **MyD-Converter-Setup.exe** | Install MyD Converter on this PC. |
| **MyD-Converter-Portable.zip** | Extract the entire ZIP and run **MyD Converter.exe** from the extracted folder. |
| **MyD-Office-Check.exe** | Optional diagnostic that creates temporary samples and tests PDF export in Word and Excel. |
| **SHA256SUMS.txt** | Compare the checksum of your download with the published value. |

Use Windows with .NET Framework 4.8 and desktop Microsoft Office. Word handles documents and Excel handles spreadsheets. The browser versions cannot perform these conversions. Open the relevant desktop application once and finish any first-run prompts before starting a batch.

## Convert a batch

1. Select **Add files** or **Add folder**. Enable subfolders if needed.
2. Save alongside the originals or browse to a destination folder.
3. Choose one PDF per workbook or one per visible sheet. Word recovery works on a temporary copy.
4. Select **Convert to PDF** and review the status of each file.

ZIP support is included. RAR creation requires a separate WinRAR installation.

## Trial and privacy

The trial counts 10 successfully converted source files. Use **Licence** to enter an activation issued by your provider. Keep activation codes, device identifiers and documents out of public issues.

Diagnostics stay on your computer. Review any report before sharing it. This public build does not send automatic support emails.

## Build from source

See [BUILD.md](BUILD.md) for prerequisites and packaging instructions. The client contains a public verification key. Licence issuance tools and private signing material are excluded.

