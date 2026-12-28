<p align="center"><img src="./banner.svg" width="100%" alt="MyD Converter — Batch convert Word and Excel files to PDF on Windows"></p>

<p align="center">
  <a href="https://github.com/mursaleen24689/myd-converter/releases/latest/download/MyD-Converter-Setup.exe"><img src="https://img.shields.io/badge/Windows_Installer-00695C?style=for-the-badge" alt="Download Windows installer"></a>
  <a href="https://github.com/mursaleen24689/myd-converter/releases/latest/download/MyD-Converter-Portable.zip"><img src="https://img.shields.io/badge/Portable_ZIP-12658C?style=for-the-badge" alt="Download portable ZIP"></a>
  <a href="https://github.com/mursaleen24689/myd-converter/releases/latest"><img src="https://img.shields.io/github/v/release/mursaleen24689/myd-converter?style=for-the-badge&amp;label=Latest&amp;color=193556" alt="Latest release"></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/License-MIT-193556?style=for-the-badge" alt="MIT license"></a>
</p>

<p align="center"><a href="#installation">Installation</a> · <a href="#terminal-installation">PowerShell</a> · <a href="#first-conversion">First conversion</a> · <a href="#activation">Activation</a> · <a href="#troubleshooting">Troubleshooting</a> · <a href="./BUILD.md">Build from source</a></p>

# MyD Converter — Word and Excel to PDF for Windows

Turn a folder of documents into PDFs in one batch. MyD uses the desktop versions of Word and Excel on your PC. The published app includes a **10-file trial**.

| Task | Options |
| --- | --- |
| Build a queue | Add individual files or folders, including subfolders if needed. |
| Organize PDFs | Save beside each original or choose a common destination. |
| Export spreadsheets | Create one PDF per workbook or one per visible worksheet. |
| Recover a document | Retry Word conversion using a temporary copy. |
| Package results | Use the included ZIP tools or a separate WinRAR installation for RAR. |

![The MyD Converter queue, PDF settings, recovery options and conversion controls](./preview.png)

## Installation

Use Windows with .NET Framework 4.8 and desktop **Word** for documents or **Excel** for spreadsheets. Open the Office app you need and finish any first-run prompts. Browser-based Office cannot perform these conversions.

The Windows downloads are **unsigned**. Before opening a file, compare its SHA-256 hash with [SHA256SUMS.txt](https://github.com/mursaleen24689/myd-converter/releases/latest/download/SHA256SUMS.txt) from the same release. The PowerShell instructions below do this automatically for v1.2.1.

### Windows installer

1. [Download MyD-Converter-Setup.exe](https://github.com/mursaleen24689/myd-converter/releases/latest/download/MyD-Converter-Setup.exe) and close any running copy of MyD.
2. Run the verified installer under your usual Windows account. The default destination is `%LOCALAPPDATA%\Programs\MyD Converter`.
3. Choose whether to create a desktop shortcut, then select **Install**.
4. Select **Open MyD Converter** on the final screen or search for **MyD Converter** in Start.

### Portable edition

1. [Download MyD-Converter-Portable.zip](https://github.com/mursaleen24689/myd-converter/releases/latest/download/MyD-Converter-Portable.zip).
2. Right-click the ZIP, choose **Extract All** and select a new folder you can write to.
3. Open the extracted folder and run **MyD Converter.exe**. Keep the configuration file and **ZIP tools** folder beside it.

## Terminal installation

Open **Windows Terminal → PowerShell** as your normal user. Choose one block below. Both pin **v1.2.1** so a newer release cannot silently change the expected file. For newer versions use the [latest release](https://github.com/mursaleen24689/myd-converter/releases/latest) and its matching checksums.

### Download, verify and launch the installer

```powershell
$base = 'https://github.com/mursaleen24689/myd-converter/releases/download/v1.2.1'
$file = Join-Path $env:TEMP 'MyD-Converter-Setup.exe'
$expected = '32ed4746b30f6c88a5f7c5c1dc0648bb36c53074ee0aa7b36884378b5cc59e8d'
Invoke-WebRequest "$base/MyD-Converter-Setup.exe" -OutFile $file -UseBasicParsing -ErrorAction Stop
if ((Get-FileHash -LiteralPath $file -Algorithm SHA256 -ErrorAction Stop).Hash -ne $expected) {
    throw 'Checksum mismatch. Do not run this file.'
}
Start-Process -FilePath $file -Wait
```

To install without the wizard, replace the **last line** above with the following [Inno Setup command](https://jrsoftware.org/ishelp/topic_setupcmdline.htm). Close MyD first. Open it from Start when installation finishes.

```powershell
$setup = Start-Process -FilePath $file -ArgumentList '/VERYSILENT /NORESTART' -Wait -PassThru
if ($setup.ExitCode -ne 0) { throw "Setup returned exit code $($setup.ExitCode)" }
```

### Download, verify and open the portable edition

```powershell
$base = 'https://github.com/mursaleen24689/myd-converter/releases/download/v1.2.1'
$file = Join-Path $env:TEMP 'MyD-Converter-Portable.zip'
$expected = '8941c808742281f9bd3464b3499b9ed88833f704455e9287c7c37fa410dd570a'
Invoke-WebRequest "$base/MyD-Converter-Portable.zip" -OutFile $file -UseBasicParsing -ErrorAction Stop
if ((Get-FileHash -LiteralPath $file -Algorithm SHA256 -ErrorAction Stop).Hash -ne $expected) {
    throw 'Checksum mismatch. Do not run this file.'
}
$folder = Join-Path $env:LOCALAPPDATA 'MyD-Portable-1.2.1'
if (Test-Path -LiteralPath $folder) { throw 'Choose a new folder to protect your existing copy.' }
Expand-Archive -LiteralPath $file -DestinationPath $folder -ErrorAction Stop
Start-Process -FilePath (Join-Path $folder 'MyD Converter.exe')
```

## First conversion

1. Select **Add files** and choose one document for a test.
2. Under **Save PDFs to**, keep the original folder or select a destination with **Browse**.
3. For spreadsheets, choose the workbook or visible-sheet option under **Excel output**.
4. Select **Convert to PDF**. Review the queue status and open the resulting PDF before processing a larger batch.

## Activation

The packaged app counts **10 successfully converted source files** in trial mode. Open **Licence**, share the request code privately with your licence provider, paste the returned activation key and select **Activate pasted key**. The public repository contains only the verification key. It cannot issue activations.

## Updates and removal

- **Installed copy** — Close MyD, verify the newest installer and run it using the same Windows account. To uninstall, open **Settings → Apps → Installed apps**, find **MyD Converter** and choose **Uninstall**.
- **Portable copy** — Extract each update to a fresh folder. Before removing an old folder, move out any documents and PDFs you saved there.

## Troubleshooting

| Symptom | What to try |
| --- | --- |
| Word or Excel will not start, including error `0x80080005` | Open the desktop app manually, complete setup, close it and retry. Run [MyD Office Check](https://github.com/mursaleen24689/myd-converter/releases/latest/download/MyD-Office-Check.exe) to test both applications with temporary samples. |
| Conversion appears stuck | Check for an Office prompt behind the main window. The checker allows up to ten minutes per application. |
| Only one Word file fails | Choose **Repair a copy and retry** under **If a Word file fails**. |
| Portable ZIP tools are missing | Extract the entire archive again into a new folder. |
| Checksum mismatch | Stop and download the file and checksums from the same release. |

Diagnostics stay on your PC. Review any report before sharing it. For [bug reports](https://github.com/mursaleen24689/myd-converter/issues), include the MyD version, Windows and Office versions, and the error message. Keep personal paths, documents, request codes and activation keys private.

## Code signing policy

**Current status** — v1.2.1 is unsigned. We are seeking SignPath Foundation review. No signing certificate or approval has been granted for this release.

Proposed attribution for future approved releases only — Free code signing provided by [SignPath.io](https://about.signpath.io/), certificate by [SignPath Foundation](https://signpath.org/).

The [individual maintainer](https://github.com/mursaleen24689) is the author, reviewer of external contributions and signing approver. Every signing request requires manual approval after checking the source revision and build. Only MyD binaries built from reviewed source are in scope. Bundled third-party tools are excluded from signing. The [Windows verification workflow](./.github/workflows/verify-windows.yml) builds unsigned files and does not publish releases.

## Privacy policy

MyD processes documents using desktop Microsoft Office. MyD does not automatically send documents, diagnostics or activation details to the maintainer. Input and output paths may be on network or cloud-synced storage you select. Microsoft Office and connected services operate under their own settings and the [Microsoft privacy statement](https://privacy.microsoft.com/privacystatement).

Trial and activation state are stored locally. A device identifier is used locally to derive the activation request code. If you choose to request a free key, share only the request code privately with the maintainer. Emailing support shares your address and the information you include. Review diagnostics for personal information before sharing. Do not post device identifiers or licence keys in public issues.

## Contact

For license requests, activation help, or project inquiries, email Mursaleen at [mursaleen@neduet.edu.pk](mailto:mursaleen@neduet.edu.pk). Please include the project name in the subject.

## Source and license

See the [build guide](./BUILD.md) for compiler requirements and packaging steps. MyD Converter source is available under the [MIT License](./LICENSE), including permission to modify and redistribute it with the required notice. The trial describes the behavior of the published binaries. The bundled 7-Zip utility has its own license and source archive in **ZIP tools**. Microsoft Office and WinRAR are separate products.
