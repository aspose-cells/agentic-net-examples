// Title: How to measure memory consumption when exporting a large Excel workbook to HTML with CSS disabled using Aspose.Cells for .NET
// Common Searches: C# measure memory usage of Aspose.Cells HTML export with ExportWorksheetCSSSeparately false | profile managed heap before and after saving a large workbook as HTML in Aspose.Cells | benchmark memory impact of Excel to HTML conversion using Aspose.Cells .NET | disable CSS in HtmlSaveOptions and track memory consumption in C# | determine memory used by Aspose.Cells when converting a 5,000‑row workbook to HTML
// Tags: Aspose.Cells HTML export memory profiling | ExportWorksheetCSSSeparately false performance | large workbook to HTML conversion benchmark | GC.GetTotalMemory usage with Aspose.Cells | C# memory measurement for Excel to HTML conversion

using System;
using System.Diagnostics;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsMemoryMeasurement
{
    // The sample creates a 5,000‑row by 50‑column workbook, applies simple styling, and saves it to HTML with ExportWorksheetCSSSeparately set to false (CSS disabled). It forces a full garbage collection, records the managed heap size using GC.GetTotalMemory before and after the Save call, computes the memory delta, and reports both memory usage and conversion time. Finally, the workbook is disposed and the output path is displayed.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated HTML file
            string outputHtmlPath = Path.Combine(Environment.CurrentDirectory, "LargeWorkbook_NoCss.html");

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create output directory: " + ex.Message);
                return;
            }

            // Create a large workbook in memory
            Workbook workbook = null;
            try
            {
                workbook = CreateLargeWorkbook();
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error creating workbook: " + ex.Message);
                return;
            }

            // Prepare HTML save options with CSS disabled
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Do not export CSS to a separate file; embed minimal CSS (effectively disabled)
                ExportWorksheetCSSSeparately = false,
                // Keep other options default
                ExportImagesAsBase64 = true,
                ExportGridLines = true
            };

            // Force a full garbage collection before measurement
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();

            // Record memory usage before conversion
            long memoryBefore = GC.GetTotalMemory(true);
            Console.WriteLine($"Memory before HTML conversion: {FormatBytes(memoryBefore)}");

            // Measure elapsed time (optional but useful)
            Stopwatch sw = Stopwatch.StartNew();

            try
            {
                // Convert workbook to HTML with the specified options
                workbook.Save(outputHtmlPath, htmlOptions);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during HTML conversion: " + ex.Message);
                workbook?.Dispose();
                return;
            }

            sw.Stop();

            // Force a full garbage collection after conversion
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();

            // Record memory usage after conversion
            long memoryAfter = GC.GetTotalMemory(true);
            Console.WriteLine($"Memory after HTML conversion:  {FormatBytes(memoryAfter)}");

            // Calculate and display the difference
            long memoryUsed = memoryAfter - memoryBefore;
            Console.WriteLine($"Approximate memory used for conversion: {FormatBytes(memoryUsed)}");
            Console.WriteLine($"Conversion elapsed time: {sw.ElapsedMilliseconds} ms");

            // Clean up
            workbook.Dispose();

            Console.WriteLine($"HTML file saved to: {outputHtmlPath}");
        }

        /// <returns>A Workbook instance populated with data.</returns>
        private static Workbook CreateLargeWorkbook()
        {
            const int totalRows = 5000;   // Adjust for desired size
            const int totalCols = 50;     // Adjust for desired size

            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate cells with sample data
            for (int row = 0; row < totalRows; row++)
            {
                for (int col = 0; col < totalCols; col++)
                {
                    // Simple deterministic data to avoid randomness overhead
                    ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Optionally apply some formatting to make the workbook more realistic
            Style style = wb.CreateStyle();
            style.Font.Size = 10;
            style.Font.Name = "Calibri";
            style.Font.Color = Color.DarkBlue;
            style.Pattern = BackgroundType.Solid;
            style.ForegroundColor = Color.LightYellow;

            // Apply style to a range (first 100 rows as an example)
            ws.Cells.CreateRange(0, 100, 0, totalCols).SetStyle(style);

            return wb;
        }

        private static string FormatBytes(long bytes)
        {
            const long KB = 1024;
            const long MB = KB * 1024;
            const long GB = MB * 1024;

            if (bytes >= GB) return $"{bytes / (double)GB:0.##} GB";
            if (bytes >= MB) return $"{bytes / (double)MB:0.##} MB";
            if (bytes >= KB) return $"{bytes / (double)KB:0.##} KB";
            return $"{bytes} B";
        }
    }
}
