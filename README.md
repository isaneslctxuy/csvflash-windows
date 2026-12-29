# CSVFlash — Ultra-Fast Offline Large CSV Viewer, Cleaner & Exporter for Windows

Open **1,000,000+ row CSV & TSV files in milliseconds** on Windows 10 & 11 — without Excel freezing, without uploading sensitive files to the cloud, and without installing 150 MB Electron bloat.

- **55 KB Native 64-bit Windows `.exe`** (zero runtime installs — works out of the box on Windows 10 & 11)
- **33 ms** to index 100,000 rows (`7.2 MB`) using byte-offset virtual streaming (`DataGridView` VirtualMode)
- **100% Local Offline Privacy** — zero telemetry, zero cloud uploads

---

## Free Edition (Forever Free)
- Instant Virtual Viewer for massive `.csv` / `.tsv` / `.txt` files (drag-and-drop or Windows *Open With*)
- Live Substring Search & Column Filter across 100k–1M+ rows
- Auto-Detect & Switch Delimiters (`,`, `;`, `\t`, `|`) and Encodings (`UTF-8`, `GBK / Chinese`, `Windows-1252`)
- Instant Column Profile Statistics (non-empty, blank, distinct count, min, max, average, sum)
- Clean UTF-8 BOM CSV & JSON Export (up to 5,000 rows)

## CSVFlash Pro ($9.90 One-Time — Zero Subscriptions)
👉 **[Get Lifetime Pro License Key ($9.90)](https://www.creem.io/product/prod_38iY0u6Qnt983ZrEqkXEYF)**
- **Unlimited Row Exports** (remove the 5,000-row cap)
- **Native Excel (`.xlsx`) Export** — preserves leading zeros (ZIP codes, phone numbers, IDs) & freezes headers without Excel installed
- **SQL `INSERT INTO` Script Generator** — `CREATE TABLE` + transaction-wrapped escaped inserts for PostgreSQL, MySQL, and SQLite
- **Massive CSV Chunk Splitter** — split 500k+ row files into clean N-row CSVs with headers preserved on every chunk
- **High-Speed Row Deduplicator & Whitespace Cleaner**

---

## Download
Grab `CSVFlash.exe` or `CSVFlash-v1.0.0-win-x64.zip` directly from the **[Releases](https://github.com/isaneslctxuy/csvflash-windows/releases)** page!

## Build From Source (Windows)
Requires only Windows built-in `.NET Framework 4.x` (`csc.exe`):
```powershell
C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe /target:winexe /platform:x64 /optimize+ /win32icon:src\csvflash.ico /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll /out:dist\CSVFlash.exe src\Program.cs src\MainForm.cs src\CsvIndexEngine.cs src\LicenseManager.cs
```
