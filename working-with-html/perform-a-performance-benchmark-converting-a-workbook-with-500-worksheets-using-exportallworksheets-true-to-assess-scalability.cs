// Title: Benchmarking the time to export a 500‑worksheet workbook to PDF with Aspose.Cells for .NET
// Common Searches: C# code to measure Aspose.Cells PDF export time for a workbook with hundreds of sheets | how long does saving a 500‑sheet workbook to PDF take using Aspose.Cells | performance testing Aspose.Cells SaveFormat.Pdf with many worksheets in .NET | benchmark Aspose.Cells export all worksheets to PDF in a large workbook | measure scalability of Aspose.Cells PDF conversion for 500 worksheets
// Tags: Aspose.Cells PDF export benchmark | large workbook performance Aspose.Cells | export all worksheets to PDF .NET | measure save time Aspose.Cells | scalability testing Aspose.Cells PDF conversion

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsBenchmark
{
    // The sample creates a workbook with 500 worksheets, fills each sheet with sample data, runs a warm‑up PDF save to avoid JIT impact, then measures and reports the elapsed time, output path, and file size of the full workbook export to PDF using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputFile = "BenchmarkExportAllWorksheets.pdf";
            const int worksheetCount = 500;

            Workbook workbook = null;

            try
            {
                // Create a new workbook
                workbook = new Workbook();

                // Add worksheets and populate some cells
                for (int i = 0; i < worksheetCount; i++)
                {
                    // Add a new worksheet (the first iteration adds the second sheet, etc.)
                    Worksheet ws = workbook.Worksheets[workbook.Worksheets.Add()];
                    ws.Name = $"Sheet{i + 1}";
                    ws.Cells["A1"].PutValue($"This is worksheet {i + 1}");
                    ws.Cells["B2"].PutValue(DateTime.Now);
                    ws.Cells["C3"].PutValue(i * 123.456);
                }

                Console.WriteLine($"Created workbook with {workbook.Worksheets.Count} worksheets.");

                // Warm‑up run to avoid JIT impact
                using (var ms = new MemoryStream())
                {
                    workbook.Save(ms, SaveFormat.Pdf);
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputFile));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Benchmark the export operation
                Stopwatch sw = Stopwatch.StartNew();
                workbook.Save(outputFile, SaveFormat.Pdf);
                sw.Stop();

                Console.WriteLine($"Export completed in {sw.Elapsed.TotalSeconds:F2} seconds.");
                Console.WriteLine($"Output file: {Path.GetFullPath(outputFile)}");
                Console.WriteLine($"File size: {new FileInfo(outputFile).Length / 1024.0:F2} KB");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the benchmark:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Release native resources
                workbook?.Dispose();
            }
        }
    }
}
