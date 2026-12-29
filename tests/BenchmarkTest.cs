using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;

namespace CSVFlash
{
    internal static class BenchmarkTest
    {
        private static void Main(string[] args)
        {
            string workDir = args.Length > 0 ? args[0] : Path.GetTempPath();
            Directory.CreateDirectory(workDir);
            string sampleCsv = Path.Combine(workDir, "bench_100k.csv");

            // 1. Generate a realistic 100,000-row (~7.5 MB) CSV with quoted commas, duplicates, and leading zeros
            using (StreamWriter sw = new StreamWriter(sampleCsv, false, new UTF8Encoding(false), 65536))
            {
                sw.WriteLine("OrderID,Customer,Country,ZipCode,Amount,Status,Note");
                for (int i = 1; i <= 100000; i++)
                {
                    int mod = i % 5;
                    string country = mod == 0 ? "Germany" : (mod == 1 ? "USA" : (mod == 2 ? "UK" : (mod == 3 ? "Japan" : "Canada")));
                    string status = (i % 10 == 0) ? "Overdue" : "Paid";
                    // Inject 500 intentional duplicate rows at the end
                    int idVal = (i > 99500) ? (i - 500) : i;
                    sw.WriteLine(string.Format("ORD-{0:D6},\"Acme, Corp #{1}\",{2},00742,{3}.50,{4},\"Fast \"\"quote\"\" note\"", idVal, idVal % 1000, country, (idVal % 900) + 10, status));
                }
            }

            CsvIndexEngine eng = new CsvIndexEngine();
            try
            {
                Stopwatch sw = Stopwatch.StartNew();
                eng.Load(sampleCsv, null, null);
                sw.Stop();
                Console.WriteLine(string.Format("LOAD: {0:N0} rows ({1:0.00} MB) indexed in {2} ms, delim='{3}', cols={4}", eng.DataRowCount, eng.FileSizeBytes / 1048576.0, sw.ElapsedMilliseconds, eng.Delimiter, eng.ColumnCount));
                if (eng.DataRowCount != 100000) throw new Exception("Expected 100,000 rows, got " + eng.DataRowCount);

                // Verify RFC-4180 quoted parsing & leading zero preservation
                string[] r0 = eng.GetRow(0);
                if (r0[1] != "Acme, Corp #1") throw new Exception("Quoted comma parse failed: " + r0[1]);
                if (r0[3] != "00742") throw new Exception("Leading zero lost: " + r0[3]);
                if (r0[6] != "Fast \"quote\" note") throw new Exception("Escaped quote parse failed: " + r0[6]);

                // 2. Benchmark Search Filter
                sw.Restart();
                List<int> overdue = eng.FilterRows("Overdue", 5);
                sw.Stop();
                Console.WriteLine(string.Format("FILTER: {0:N0} matches in {1} ms", overdue.Count, sw.ElapsedMilliseconds));
                if (overdue.Count != 10000) throw new Exception("Expected 10,000 overdue rows, got " + overdue.Count);

                // 3. Column Stats
                ColumnStats st = eng.ComputeColumnStats(4, null, 100000);
                Console.WriteLine(string.Format("STATS: scanned={0:N0}, numeric={1:N0}, min={2}, max={3}", st.ScannedRows, st.NumericCount, st.MinValue, st.MaxValue));
                if (st.NumericCount != 100000) throw new Exception("Numeric count mismatch");

                // 4. Deduplicate Export
                string dedupPath = Path.Combine(workDir, "out_dedup.csv");
                ExportResult dRes = eng.ExportCsv(dedupPath, null, 0, true, true);
                Console.WriteLine(string.Format("DEDUP: kept={0:N0}, skipped={1:N0}", dRes.WrittenRows, dRes.DuplicatesSkipped));
                if (dRes.DuplicatesSkipped != 500 || dRes.WrittenRows != 99500) throw new Exception("Dedup mismatch");

                // 5. Native XLSX Export (first 500 overdue rows)
                string xlsxPath = Path.Combine(workDir, "out_sample.xlsx");
                ExportResult xRes = eng.ExportXlsx(xlsxPath, overdue, 500);
                Console.WriteLine(string.Format("XLSX: wrote {0:N0} rows -> {1} bytes", xRes.WrittenRows, new FileInfo(xlsxPath).Length));

                // 6. SQL Export
                string sqlPath = Path.Combine(workDir, "out_sample.sql");
                ExportResult sRes = eng.ExportSql(sqlPath, "orders", overdue, 50);
                Console.WriteLine(string.Format("SQL: wrote {0:N0} INSERTs -> {1} bytes", sRes.WrittenRows, new FileInfo(sqlPath).Length));

                // 7. Split CSV
                string splitDir = Path.Combine(workDir, "split_parts");
                ExportResult spRes = eng.SplitCsv(splitDir, "bench", 30000);
                Console.WriteLine(string.Format("SPLIT: {0:N0} rows -> {1} files", spRes.WrittenRows, spRes.FilesCreated));
                if (spRes.FilesCreated != 4) throw new Exception("Expected 4 split files");

                Console.WriteLine("ALL_BENCHMARK_TESTS_PASSED");
            }
            finally
            {
                eng.Dispose();
            }
        }
    }
}
