// Title: Measure memory usage while converting a large Excel workbook to HTML with CSS using Aspose.Cells for .NET
// Common Searches: C# how to profile memory consumption during Aspose.Cells HTML export | Aspose.Cells convert 5000 rows workbook to HTML with separate CSS and monitor memory | measure GC.GetTotalMemory before and after workbook.Save in Aspose.Cells | track conversion time and memory for large Excel to HTML conversion in .NET | performance testing Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately
// Tags: Aspose.Cells HTML conversion memory profiling | HtmlSaveOptions ExportWorksheetCSSSeparately performance | C# GC memory measurement around workbook.Save | large workbook to HTML with external CSS Aspose.Cells | conversion time tracking using Stopwatch Aspose.Cells

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMemoryMeasurement
{
    // The example creates a 5,000‑row by 50‑column workbook, fills it with sample data, and configures HtmlSaveOptions to export CSS to a separate file while keeping images external. It forces garbage collection, records total memory before conversion, measures elapsed time with a Stopwatch, saves the workbook as HTML, then records memory after conversion to calculate additional memory usage, and outputs a detailed performance report.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path for the generated HTML file
                string outputHtmlPath = Path.Combine(Directory.GetCurrentDirectory(), "LargeWorkbook.html");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a large workbook programmatically
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Define size of the workbook (e.g., 5000 rows x 50 columns)
                const int totalRows = 5000;
                const int totalCols = 50;

                // Fill the worksheet with sample data
                for (int row = 0; row < totalRows; row++)
                {
                    for (int col = 0; col < totalCols; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Configure HTML save options with CSS enabled
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Export CSS to a separate file (enables CSS usage)
                    ExportWorksheetCSSSeparately = true,
                    // Keep images as external files (not base64) to reflect realistic large export
                    ExportImagesAsBase64 = false,
                    // Keep grid lines for visual completeness
                    ExportGridLines = true
                };

                // Measure memory before conversion
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                long memoryBefore = GC.GetTotalMemory(true);

                // Measure time taken for conversion
                Stopwatch sw = Stopwatch.StartNew();

                // Perform the conversion
                workbook.Save(outputHtmlPath, htmlOptions);

                sw.Stop();

                // Measure memory after conversion
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                long memoryAfter = GC.GetTotalMemory(true);

                long memoryUsed = memoryAfter - memoryBefore;
                double memoryUsedMB = memoryUsed / (1024.0 * 1024.0);

                Console.WriteLine("=== Aspose.Cells HTML Conversion Memory Report ===");
                Console.WriteLine($"Workbook size: {totalRows} rows x {totalCols} columns");
                Console.WriteLine($"Output HTML file: {outputHtmlPath}");
                Console.WriteLine($"Conversion time: {sw.Elapsed.TotalSeconds:F2} seconds");
                Console.WriteLine($"Memory before conversion: {memoryBefore / (1024.0 * 1024.0):F2} MB");
                Console.WriteLine($"Memory after conversion : {memoryAfter / (1024.0 * 1024.0):F2} MB");
                Console.WriteLine($"Additional memory used  : {memoryUsedMB:F2} MB");
                Console.WriteLine("Conversion completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the conversion process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
