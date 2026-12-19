// Title: Measure Aspose.Cells HTML export speed for a 10,000‑row worksheet with and without grid lines using HtmlSaveOptions in .NET
// Common Searches: Aspose.Cells how to time HTML export of large worksheet in C# | compare default HtmlSaveOptions vs ExportGridLines false performance Aspose.Cells | benchmark saving 10k rows to HTML with Aspose.Cells .NET | measure impact of disabling grid lines on Aspose.Cells HTML conversion speed | C# code to evaluate Aspose.Cells HTML export time for big workbooks
// Tags: Aspose.Cells HTML export performance benchmarking | HtmlSaveOptions ExportGridLines false optimization | large worksheet HTML conversion .NET | measure save time Aspose.Cells C# | disable grid lines Aspose.Cells HTML output

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

// The sample creates a 10,000‑row by 10‑column workbook, fills it with numeric data, then saves it twice to HTML: once with default HtmlSaveOptions and once with ExportGridLines set to false. Stopwatch timers record the elapsed milliseconds for each save, allowing developers to compare the performance impact of disabling grid lines on large worksheets.
class Program
{
    static void Main()
    {
        // Paths for the generated HTML files
        const string defaultHtmlPath = "Workbook_Default.html";
        const string optimizedHtmlPath = "Workbook_Optimized.html";

        try
        {
            // Create a workbook with a large amount of data (e.g., 10,000 rows × 10 columns)
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            const int totalRows = 10000;
            const int totalCols = 10;

            // Populate the worksheet with sample numeric data
            for (int row = 0; row < totalRows; row++)
            {
                for (int col = 0; col < totalCols; col++)
                {
                    sheet.Cells[row, col].PutValue(row * totalCols + col);
                }
            }

            // Ensure formulas are calculated (not strictly needed for plain values)
            workbook.CalculateFormula();

            // -----------------------------------------------------------------
            // 1. Save using default HTML options
            // -----------------------------------------------------------------
            Stopwatch swDefault = Stopwatch.StartNew();

            HtmlSaveOptions defaultOptions = new HtmlSaveOptions(SaveFormat.Html);
            // No special options set – defaults are used
            workbook.Save(defaultHtmlPath, defaultOptions);

            swDefault.Stop();
            Console.WriteLine($"Default HTML save time: {swDefault.ElapsedMilliseconds} ms");

            // -----------------------------------------------------------------
            // 2. Save using an optimized HTML option (e.g., disable grid lines)
            //    This demonstrates how changing options can affect performance.
            // -----------------------------------------------------------------
            Stopwatch swOptimized = Stopwatch.StartNew();

            HtmlSaveOptions optimizedOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                // Disabling grid lines can reduce the amount of HTML generated
                ExportGridLines = false
            };
            workbook.Save(optimizedHtmlPath, optimizedOptions);

            swOptimized.Stop();
            Console.WriteLine($"Optimized HTML save time: {swOptimized.ElapsedMilliseconds} ms");

            // -----------------------------------------------------------------
            // Result comparison
            // -----------------------------------------------------------------
            long diff = swDefault.ElapsedMilliseconds - swOptimized.ElapsedMilliseconds;
            if (diff > 0)
            {
                Console.WriteLine($"Optimized save was {diff} ms ({(diff * 100.0 / swDefault.ElapsedMilliseconds):F2}%) faster.");
            }
            else if (diff < 0)
            {
                Console.WriteLine($"Optimized save was slower by {-diff} ms.");
            }
            else
            {
                Console.WriteLine("Both saves took the same amount of time.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }

        // Keep console window open when run outside of an IDE
        Console.WriteLine("Press any key to exit...");
        Console.ReadKey();
    }
}
