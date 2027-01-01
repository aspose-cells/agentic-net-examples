// Title: Benchmark HTML export performance of a large workbook using HtmlCrossType.Cross versus HtmlCrossType.Default with Aspose.Cells in C#
// Common Searches: how to benchmark Aspose.Cells HTML export speed with HtmlCrossType.Cross in C# | measure time to save a 20,000‑row workbook to HTML using Aspose.Cells HtmlSaveOptions | compare HtmlCrossType.Default and HtmlCrossType.Cross performance for large worksheets in .NET | C# code example for profiling Aspose.Cells HTML conversion of a large Excel file
// Tags: Aspose.Cells HTML export performance | cross‑type HTML rendering benchmark | large workbook HTML conversion timing | C# HtmlSaveOptions export profiling | Aspose.Cells HtmlCrossType comparison

using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlCrossTypePerformance
{
    // The sample creates a 20,000‑row by 50‑column workbook, fills each cell with a calculated value, and then measures the elapsed time to save the workbook to HTML using HtmlSaveOptions with HtmlCrossType.Default and HtmlCrossType.Cross. It reports the duration for each setting and the difference, allowing developers to evaluate cross‑type rendering performance for large spreadsheets.
    class Program
    {
        // Adjust these constants to control the size of the test workbook.
        private const int RowCount = 20000;   // Number of rows
        private const int ColumnCount = 50;   // Number of columns

        static void Main(string[] args)
        {
            try
            {
                // License handling (if you have a license file, uncomment and set the correct path)
                // var license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                // 1. Create a large workbook and fill it with sample data.
                Workbook workbook = CreateLargeWorkbook(RowCount, ColumnCount);

                // 2. Measure export time using HtmlCrossType.Default (the default behavior).
                var defaultTime = MeasureExportTime(workbook, HtmlCrossType.Default, "LargeWorkbook_Default.html");
                Console.WriteLine($"Export with HtmlCrossType.Default completed in {defaultTime.TotalSeconds:F2} seconds.");

                // 3. Measure export time using HtmlCrossType.Cross (cross‑type rendering).
                var crossTime = MeasureExportTime(workbook, HtmlCrossType.Cross, "LargeWorkbook_Cross.html");
                Console.WriteLine($"Export with HtmlCrossType.Cross completed in {crossTime.TotalSeconds:F2} seconds.");

                // 4. Summary
                Console.WriteLine();
                Console.WriteLine("=== Summary ===");
                Console.WriteLine($"Default : {defaultTime.TotalMilliseconds} ms");
                Console.WriteLine($"Cross   : {crossTime.TotalMilliseconds} ms");
                Console.WriteLine($"Difference (Cross - Default) : {crossTime.TotalMilliseconds - defaultTime.TotalMilliseconds} ms");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        private static Workbook CreateLargeWorkbook(int rows, int columns)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Populate the worksheet with data.
                for (int r = 0; r < rows; r++)
                {
                    for (int c = 0; c < columns; c++)
                    {
                        // Example value: (row index + 1) * (column index + 1)
                        cells[r, c].PutValue((r + 1) * (c + 1));
                    }
                }

                // Force calculation of any formulas (none in this case, but good practice for large sheets)
                wb.CalculateFormula();

                return wb;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create workbook: {ex.Message}");
                throw;
            }
        }

        private static TimeSpan MeasureExportTime(Workbook workbook, HtmlCrossType crossType, string outputFileName)
        {
            try
            {
                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputFileName);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Configure HTML save options.
                HtmlSaveOptions saveOptions = new HtmlSaveOptions(SaveFormat.Html);

                // HtmlCrossType property may not exist in older versions; set it via reflection if available.
                PropertyInfo prop = typeof(HtmlSaveOptions).GetProperty("HtmlCrossType");
                if (prop != null && prop.CanWrite)
                {
                    prop.SetValue(saveOptions, crossType);
                }

                // Optional: reduce memory usage for very large files.
                // saveOptions.ExportActiveWorksheetOnly = true;

                Stopwatch sw = Stopwatch.StartNew();

                // Perform the export.
                workbook.Save(outputFileName, saveOptions);

                sw.Stop();
                return sw.Elapsed;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Export failed for '{outputFileName}': {ex.Message}");
                throw;
            }
        }
    }
}
