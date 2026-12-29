using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace CSVFlash
{
    public sealed class ColumnStats
    {
        public string ColumnName;
        public int ScannedRows;
        public int NonEmptyCount;
        public int EmptyCount;
        public int DistinctCount;
        public bool DistinctCapped;
        public int NumericCount;
        public double MinValue;
        public double MaxValue;
        public double SumValue;
    }

    public sealed class ExportResult
    {
        public int WrittenRows;
        public int DuplicatesSkipped;
        public int FilesCreated;
    }

    public sealed class CsvIndexEngine : IDisposable
    {
        private FileStream _stream;
        private readonly object _ioLock = new object();
        private readonly List<long> _rowOffsets = new List<long>();
        private readonly Dictionary<int, string[]> _cache = new Dictionary<int, string[]>();
        private readonly Queue<int> _cacheOrder = new Queue<int>();
        private const int MaxCacheRows = 512;

        public string FilePath { get; private set; }
        public long FileSizeBytes { get; private set; }
        public char Delimiter { get; private set; }
        public Encoding FileEncoding { get; private set; }
        public string[] Headers { get; private set; }
        public int DataRowCount { get { return _rowOffsets.Count; } }
        public int ColumnCount { get { return Headers == null ? 0 : Headers.Length; } }

        public void Load(string filePath, char? forcedDelimiter, Encoding forcedEncoding)
        {
            Close();
            if (!File.Exists(filePath))
                throw new FileNotFoundException("CSV file not found.", filePath);

            FilePath = filePath;
            FileInfo fi = new FileInfo(filePath);
            FileSizeBytes = fi.Length;

            FileEncoding = forcedEncoding ?? DetectEncoding(filePath);
            Delimiter = forcedDelimiter.HasValue ? forcedDelimiter.Value : DetectDelimiter(filePath, FileEncoding);

            _stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 65536);
            IndexAllRows();
        }

        public void Close()
        {
            lock (_ioLock)
            {
                if (_stream != null)
                {
                    _stream.Dispose();
                    _stream = null;
                }
                _rowOffsets.Clear();
                _cache.Clear();
                _cacheOrder.Clear();
                Headers = new string[0];
            }
        }

        public void Dispose()
        {
            Close();
        }

        private static Encoding DetectEncoding(string filePath)
        {
            byte[] bom = new byte[4];
            int read;
            using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                read = fs.Read(bom, 0, 4);
            }
            if (read >= 3 && bom[0] == 0xEF && bom[1] == 0xBB && bom[2] == 0xBF)
                return new UTF8Encoding(false);
            if (read >= 2 && bom[0] == 0xFF && bom[1] == 0xFE)
                return Encoding.Unicode;
            if (read >= 2 && bom[0] == 0xFE && bom[1] == 0xFF)
                return Encoding.BigEndianUnicode;
            return new UTF8Encoding(false);
        }

        private static char DetectDelimiter(string filePath, Encoding enc)
        {
            string sample = string.Empty;
            using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (StreamReader sr = new StreamReader(fs, enc, true, 4096))
            {
                char[] buf = new char[4096];
                int n = sr.Read(buf, 0, buf.Length);
                if (n > 0) sample = new string(buf, 0, n);
            }
            string firstLine = sample;
            int nl = sample.IndexOf('\n');
            if (nl >= 0) firstLine = sample.Substring(0, nl);

            char[] candidates = new char[] { ',', ';', '\t', '|' };
            char best = ',';
            int bestCount = -1;
            for (int i = 0; i < candidates.Length; i++)
            {
                int cnt = CountOutsideQuotes(firstLine, candidates[i]);
                if (cnt > bestCount)
                {
                    bestCount = cnt;
                    best = candidates[i];
                }
            }
            return bestCount > 0 ? best : ',';
        }

        private static int CountOutsideQuotes(string line, char sep)
        {
            bool inQuotes = false;
            int count = 0;
            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];
                if (c == '"') inQuotes = !inQuotes;
                else if (c == sep && !inQuotes) count++;
            }
            return count;
        }

        private void IndexAllRows()
        {
            _rowOffsets.Clear();
            _cache.Clear();
            _cacheOrder.Clear();

            long fileLen = _stream.Length;
            if (fileLen == 0)
            {
                Headers = new string[0];
                return;
            }

            // Skip UTF-8 BOM if present
            long startPos = 0;
            byte[] head = new byte[3];
            _stream.Position = 0;
            int hRead = _stream.Read(head, 0, 3);
            if (hRead == 3 && head[0] == 0xEF && head[1] == 0xBB && head[2] == 0xBF)
            {
                startPos = 3;
            }

            _stream.Position = startPos;
            const int BufSize = 262144;
            byte[] buf = new byte[BufSize];
            bool inQuotes = false;
            long pos = startPos;
            long currentRowStart = startPos;
            bool hasHeader = false;
            long headerEnd = startPos;

            int bytesRead;
            while ((bytesRead = _stream.Read(buf, 0, BufSize)) > 0)
            {
                for (int i = 0; i < bytesRead; i++)
                {
                    byte b = buf[i];
                    if (b == (byte)'"')
                    {
                        inQuotes = !inQuotes;
                    }
                    else if (b == (byte)'\n' && !inQuotes)
                    {
                        long nextRowStart = pos + i + 1;
                        if (!hasHeader)
                        {
                            hasHeader = true;
                            headerEnd = pos + i;
                        }
                        else if (currentRowStart < pos + i)
                        {
                            _rowOffsets.Add(currentRowStart);
                        }
                        currentRowStart = nextRowStart;
                    }
                }
                pos += bytesRead;
            }

            // Trailing row without newline
            if (!hasHeader)
            {
                headerEnd = fileLen;
                hasHeader = true;
            }
            else if (currentRowStart < fileLen)
            {
                _rowOffsets.Add(currentRowStart);
            }

            string headerLine = ReadRecordText(startPos, headerEnd);
            Headers = ParseCsvLine(headerLine, Delimiter);
            for (int c = 0; c < Headers.Length; c++)
            {
                if (string.IsNullOrWhiteSpace(Headers[c]))
                    Headers[c] = "Column_" + (c + 1).ToString(CultureInfo.InvariantCulture);
                else
                    Headers[c] = Headers[c].Trim();
            }
        }

        private string ReadRecordText(long startOffset, long endOffsetExclusive)
        {
            long len = endOffsetExclusive - startOffset;
            if (len <= 0) return string.Empty;
            if (len > 4 * 1024 * 1024) len = 4 * 1024 * 1024;
            byte[] bytes = new byte[len];
            _stream.Position = startOffset;
            int read = _stream.Read(bytes, 0, (int)len);
            while (read > 0 && (bytes[read - 1] == (byte)'\r' || bytes[read - 1] == (byte)'\n'))
                read--;
            return FileEncoding.GetString(bytes, 0, read);
        }

        public string[] GetRow(int rowIndex)
        {
            if (rowIndex < 0 || rowIndex >= _rowOffsets.Count)
                return new string[0];

            lock (_ioLock)
            {
                string[] cached;
                if (_cache.TryGetValue(rowIndex, out cached))
                    return cached;

                long start = _rowOffsets[rowIndex];
                long end = (rowIndex + 1 < _rowOffsets.Count) ? _rowOffsets[rowIndex + 1] : _stream.Length;
                string raw = ReadRecordText(start, end);
                string[] fields = ParseCsvLine(raw, Delimiter);

                if (_cache.Count >= MaxCacheRows && _cacheOrder.Count > 0)
                {
                    int evict = _cacheOrder.Dequeue();
                    _cache.Remove(evict);
                }
                _cache[rowIndex] = fields;
                _cacheOrder.Enqueue(rowIndex);
                return fields;
            }
        }

        public static string[] ParseCsvLine(string line, char delimiter)
        {
            if (string.IsNullOrEmpty(line)) return new string[0];
            List<string> cols = new List<string>();
            StringBuilder sb = new StringBuilder();
            bool inQuotes = false;

            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];
                if (inQuotes)
                {
                    if (c == '"')
                    {
                        if (i + 1 < line.Length && line[i + 1] == '"')
                        {
                            sb.Append('"');
                            i++;
                        }
                        else
                        {
                            inQuotes = false;
                        }
                    }
                    else
                    {
                        sb.Append(c);
                    }
                }
                else
                {
                    if (c == '"' && sb.Length == 0)
                    {
                        inQuotes = true;
                    }
                    else if (c == delimiter)
                    {
                        cols.Add(sb.ToString());
                        sb.Length = 0;
                    }
                    else
                    {
                        sb.Append(c);
                    }
                }
            }
            cols.Add(sb.ToString());
            return cols.ToArray();
        }

        public static string EscapeCsvField(string val, char delimiter)
        {
            if (val == null) return string.Empty;
            bool needQuote = val.IndexOf(delimiter) >= 0 || val.IndexOf('"') >= 0 || val.IndexOf('\n') >= 0 || val.IndexOf('\r') >= 0;
            if (!needQuote) return val;
            return "\"" + val.Replace("\"", "\"\"") + "\"";
        }

        public List<int> FilterRows(string query, int columnIndex)
        {
            List<int> matches = new List<int>();
            if (string.IsNullOrEmpty(query))
            {
                for (int i = 0; i < _rowOffsets.Count; i++) matches.Add(i);
                return matches;
            }

            string needle = query.Trim();
            for (int i = 0; i < _rowOffsets.Count; i++)
            {
                string[] row = GetRow(i);
                if (columnIndex >= 0)
                {
                    if (columnIndex < row.Length && row[columnIndex] != null &&
                        row[columnIndex].IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        matches.Add(i);
                    }
                }
                else
                {
                    for (int c = 0; c < row.Length; c++)
                    {
                        if (row[c] != null && row[c].IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            matches.Add(i);
                            break;
                        }
                    }
                }
            }
            return matches;
        }

        public ColumnStats ComputeColumnStats(int columnIndex, IList<int> activeRows, int maxScanRows)
        {
            ColumnStats stats = new ColumnStats();
            stats.ColumnName = (columnIndex >= 0 && columnIndex < Headers.Length) ? Headers[columnIndex] : "Column";
            stats.MinValue = double.MaxValue;
            stats.MaxValue = double.MinValue;

            HashSet<string> distinct = new HashSet<string>(StringComparer.Ordinal);
            int total = activeRows != null ? activeRows.Count : _rowOffsets.Count;
            int limit = Math.Min(total, maxScanRows);

            for (int idx = 0; idx < limit; idx++)
            {
                int rowIndex = activeRows != null ? activeRows[idx] : idx;
                string[] row = GetRow(rowIndex);
                string val = (columnIndex < row.Length && row[columnIndex] != null) ? row[columnIndex].Trim() : string.Empty;
                stats.ScannedRows++;
                if (val.Length == 0)
                {
                    stats.EmptyCount++;
                    continue;
                }
                stats.NonEmptyCount++;
                if (distinct.Count < 50000)
                    distinct.Add(val);
                else
                    stats.DistinctCapped = true;

                double num;
                if (double.TryParse(val.Replace(",", ""), NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out num))
                {
                    stats.NumericCount++;
                    stats.SumValue += num;
                    if (num < stats.MinValue) stats.MinValue = num;
                    if (num > stats.MaxValue) stats.MaxValue = num;
                }
            }
            stats.DistinctCount = distinct.Count;
            return stats;
        }

        public ExportResult ExportCsv(string outPath, IList<int> rowIndices, int maxRows, bool deduplicate, bool trimWhitespace)
        {
            ExportResult res = new ExportResult();
            res.FilesCreated = 1;
            HashSet<string> seen = deduplicate ? new HashSet<string>(StringComparer.Ordinal) : null;
            int total = rowIndices != null ? rowIndices.Count : _rowOffsets.Count;
            int limit = maxRows > 0 ? Math.Min(total, maxRows) : total;

            using (StreamWriter sw = new StreamWriter(outPath, false, new UTF8Encoding(true), 65536))
            {
                sw.WriteLine(FormatCsvRow(Headers, ',', trimWhitespace));
                for (int i = 0; i < limit; i++)
                {
                    int rIdx = rowIndices != null ? rowIndices[i] : i;
                    string[] row = GetRow(rIdx);
                    string line = FormatCsvRow(row, ',', trimWhitespace);
                    if (deduplicate)
                    {
                        if (!seen.Add(line))
                        {
                            res.DuplicatesSkipped++;
                            continue;
                        }
                    }
                    sw.WriteLine(line);
                    res.WrittenRows++;
                }
            }
            return res;
        }

        private static string FormatCsvRow(string[] row, char delimiter, bool trim)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < row.Length; i++)
            {
                if (i > 0) sb.Append(delimiter);
                string cell = row[i] ?? string.Empty;
                if (trim) cell = cell.Trim();
                sb.Append(EscapeCsvField(cell, delimiter));
            }
            return sb.ToString();
        }

        public ExportResult ExportJson(string outPath, IList<int> rowIndices, int maxRows)
        {
            ExportResult res = new ExportResult();
            res.FilesCreated = 1;
            int total = rowIndices != null ? rowIndices.Count : _rowOffsets.Count;
            int limit = maxRows > 0 ? Math.Min(total, maxRows) : total;

            using (StreamWriter sw = new StreamWriter(outPath, false, new UTF8Encoding(false), 65536))
            {
                sw.WriteLine("[");
                for (int i = 0; i < limit; i++)
                {
                    int rIdx = rowIndices != null ? rowIndices[i] : i;
                    string[] row = GetRow(rIdx);
                    StringBuilder sb = new StringBuilder();
                    sb.Append("  {");
                    for (int c = 0; c < Headers.Length; c++)
                    {
                        if (c > 0) sb.Append(", ");
                        string key = EscapeJsonString(Headers[c]);
                        string val = (c < row.Length && row[c] != null) ? EscapeJsonString(row[c]) : string.Empty;
                        sb.Append('"').Append(key).Append("\": \"").Append(val).Append('"');
                    }
                    sb.Append(i < limit - 1 ? "}," : "}");
                    sw.WriteLine(sb.ToString());
                    res.WrittenRows++;
                }
                sw.WriteLine("]");
            }
            return res;
        }

        private static string EscapeJsonString(string s)
        {
            if (string.IsNullOrEmpty(s)) return string.Empty;
            StringBuilder sb = new StringBuilder(s.Length + 8);
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                switch (c)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\b': sb.Append("\\b"); break;
                    case '\f': sb.Append("\\f"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    default:
                        if (c < 32) sb.AppendFormat("\\u{0:x4}", (int)c);
                        else sb.Append(c);
                        break;
                }
            }
            return sb.ToString();
        }

        public ExportResult ExportSql(string outPath, string tableName, IList<int> rowIndices, int maxRows)
        {
            ExportResult res = new ExportResult();
            res.FilesCreated = 1;
            string safeTable = SanitizeSqlIdent(string.IsNullOrWhiteSpace(tableName) ? "imported_csv" : tableName);
            int total = rowIndices != null ? rowIndices.Count : _rowOffsets.Count;
            int limit = maxRows > 0 ? Math.Min(total, maxRows) : total;

            StringBuilder colList = new StringBuilder();
            for (int c = 0; c < Headers.Length; c++)
            {
                if (c > 0) colList.Append(", ");
                colList.Append('"').Append(SanitizeSqlIdent(Headers[c])).Append('"');
            }

            using (StreamWriter sw = new StreamWriter(outPath, false, new UTF8Encoding(false), 65536))
            {
                sw.WriteLine("-- Generated by CSVFlash Pro (Offline)");
                sw.WriteLine("CREATE TABLE IF NOT EXISTS \"" + safeTable + "\" (");
                for (int c = 0; c < Headers.Length; c++)
                {
                    sw.Write("  \"" + SanitizeSqlIdent(Headers[c]) + "\" TEXT");
                    sw.WriteLine(c < Headers.Length - 1 ? "," : "");
                }
                sw.WriteLine(");");
                sw.WriteLine();
                sw.WriteLine("BEGIN TRANSACTION;");

                for (int i = 0; i < limit; i++)
                {
                    int rIdx = rowIndices != null ? rowIndices[i] : i;
                    string[] row = GetRow(rIdx);
                    StringBuilder vals = new StringBuilder();
                    for (int c = 0; c < Headers.Length; c++)
                    {
                        if (c > 0) vals.Append(", ");
                        string raw = (c < row.Length) ? row[c] : null;
                        if (string.IsNullOrEmpty(raw))
                        {
                            vals.Append("NULL");
                        }
                        else
                        {
                            vals.Append('\'').Append(raw.Replace("'", "''")).Append('\'');
                        }
                    }
                    sw.WriteLine("INSERT INTO \"" + safeTable + "\" (" + colList.ToString() + ") VALUES (" + vals.ToString() + ");");
                    res.WrittenRows++;
                }
                sw.WriteLine("COMMIT;");
            }
            return res;
        }

        private static string SanitizeSqlIdent(string s)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (char.IsLetterOrDigit(c) || c == '_') sb.Append(c);
                else if (c == ' ' || c == '-') sb.Append('_');
            }
            return sb.Length > 0 ? sb.ToString() : "col";
        }

        public ExportResult ExportXlsx(string outPath, IList<int> rowIndices, int maxRows)
        {
            ExportResult res = new ExportResult();
            res.FilesCreated = 1;
            int total = rowIndices != null ? rowIndices.Count : _rowOffsets.Count;
            int limit = maxRows > 0 ? Math.Min(total, maxRows) : total;
            // Excel hard limit is 1,048,575 data rows + 1 header
            if (limit > 1048575) limit = 1048575;

            if (File.Exists(outPath)) File.Delete(outPath);

            using (FileStream fs = new FileStream(outPath, FileMode.Create, FileAccess.Write))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create, false, new UTF8Encoding(false)))
            {
                WriteZipEntry(zip, "[Content_Types].xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                    "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                    "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
                    "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                    "</Types>");

                WriteZipEntry(zip, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                    "</Relationships>");

                WriteZipEntry(zip, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                    "<sheets><sheet name=\"CSVFlash_Export\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");

                WriteZipEntry(zip, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                    "</Relationships>");

                WriteZipEntry(zip, "xl/styles.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                    "<fonts count=\"2\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"11\"/><color rgb=\"FFFFFFFF\"/><name val=\"Calibri\"/></font></fonts>" +
                    "<fills count=\"3\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill><fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF1E293B\"/></patternFill></fill></fills>" +
                    "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                    "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                    "<cellXfs count=\"2\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/><xf numFmtId=\"0\" fontId=\"1\" fillId=\"2\" borderId=\"0\" applyFont=\"1\" applyFill=\"1\"/></cellXfs>" +
                    "</styleSheet>");

                ZipArchiveEntry sheetEntry = zip.CreateEntry("xl/worksheets/sheet1.xml", CompressionLevel.Fastest);
                using (StreamWriter sw = new StreamWriter(sheetEntry.Open(), new UTF8Encoding(false), 65536))
                {
                    sw.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
                    sw.Write("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
                    sw.Write("<sheetViews><sheetView workbookViewId=\"0\"><pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/></sheetView></sheetViews>");
                    sw.Write("<sheetData>");

                    // Header row
                    sw.Write("<row r=\"1\">");
                    for (int c = 0; c < Headers.Length; c++)
                    {
                        sw.Write("<c r=\"" + ColLetter(c) + "1\" t=\"inlineStr\" s=\"1\"><is><t>" + EscXml(Headers[c]) + "</t></is></c>");
                    }
                    sw.Write("</row>");

                    // Data rows
                    for (int i = 0; i < limit; i++)
                    {
                        int rIdx = rowIndices != null ? rowIndices[i] : i;
                        int excelRow = i + 2;
                        string[] row = GetRow(rIdx);
                        sw.Write("<row r=\"" + excelRow.ToString(CultureInfo.InvariantCulture) + "\">");
                        for (int c = 0; c < Headers.Length; c++)
                        {
                            string val = (c < row.Length && row[c] != null) ? row[c] : string.Empty;
                            if (val.Length == 0) continue;
                            string cellRef = ColLetter(c) + excelRow.ToString(CultureInfo.InvariantCulture);
                            double num;
                            bool isLeadingZero = val.Length > 1 && val[0] == '0' && val[1] != '.';
                            if (!isLeadingZero && val.Length <= 15 && double.TryParse(val, NumberStyles.Float, CultureInfo.InvariantCulture, out num) && !double.IsNaN(num) && !double.IsInfinity(num))
                            {
                                sw.Write("<c r=\"" + cellRef + "\"><v>" + num.ToString("R", CultureInfo.InvariantCulture) + "</v></c>");
                            }
                            else
                            {
                                sw.Write("<c r=\"" + cellRef + "\" t=\"inlineStr\"><is><t>" + EscXml(val) + "</t></is></c>");
                            }
                        }
                        sw.Write("</row>");
                        res.WrittenRows++;
                    }
                    sw.Write("</sheetData></worksheet>");
                }
            }
            return res;
        }

        public ExportResult SplitCsv(string outputDir, string baseName, int rowsPerChunk)
        {
            if (rowsPerChunk < 1) rowsPerChunk = 10000;
            Directory.CreateDirectory(outputDir);
            ExportResult res = new ExportResult();
            int total = _rowOffsets.Count;
            int chunkIdx = 0;
            string headerLine = FormatCsvRow(Headers, ',', false);

            for (int start = 0; start < total; start += rowsPerChunk)
            {
                chunkIdx++;
                string partFile = Path.Combine(outputDir, string.Format("{0}_part_{1:D3}.csv", baseName, chunkIdx));
                int end = Math.Min(total, start + rowsPerChunk);
                using (StreamWriter sw = new StreamWriter(partFile, false, new UTF8Encoding(true), 65536))
                {
                    sw.WriteLine(headerLine);
                    for (int r = start; r < end; r++)
                    {
                        sw.WriteLine(FormatCsvRow(GetRow(r), ',', false));
                        res.WrittenRows++;
                    }
                }
                res.FilesCreated++;
            }
            return res;
        }

        private static void WriteZipEntry(ZipArchive zip, string entryName, string content)
        {
            ZipArchiveEntry e = zip.CreateEntry(entryName, CompressionLevel.Optimal);
            using (StreamWriter sw = new StreamWriter(e.Open(), new UTF8Encoding(false)))
            {
                sw.Write(content);
            }
        }

        private static string ColLetter(int idx)
        {
            StringBuilder sb = new StringBuilder();
            int n = idx + 1;
            while (n > 0)
            {
                int r = (n - 1) % 26;
                sb.Insert(0, (char)('A' + r));
                n = (n - 1) / 26;
            }
            return sb.ToString();
        }

        private static string EscXml(string s)
        {
            if (string.IsNullOrEmpty(s)) return string.Empty;
            StringBuilder sb = new StringBuilder(s.Length);
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '&') sb.Append("&amp;");
                else if (c == '<') sb.Append("&lt;");
                else if (c == '>') sb.Append("&gt;");
                else if (c == '"') sb.Append("&quot;");
                else if (c == '\t' || c == '\n' || c == '\r' || c >= 0x20) sb.Append(c);
            }
            return sb.ToString();
        }
    }
}
