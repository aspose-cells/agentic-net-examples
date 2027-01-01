// Title: Benchmark PDF export time for a 10,000‑row workbook with Japanese‑localized charts in Aspose.Cells for .NET
// Common Searches: how to benchmark Aspose.Cells PDF export speed for a workbook with 10,000 rows and charts in C# | performance impact of setting workbook culture to ja-JP when exporting charts to PDF with Aspose.Cells | measure export time difference between localized and default chart titles using Aspose.Cells .NET | C# code to time PDF generation of large workbook with localized chart titles in Aspose.Cells | Aspose.Cells chart localization effect on PDF export duration for large datasets
// Tags: Aspose.Cells PDF export timing | large workbook chart performance benchmark | Japanese culture workbook settings | chart title localization C# | export latency measurement Aspose.Cells

using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a 10,000‑row, 5‑column workbook, adds a column chart, optionally applies Japanese culture and localized titles, then saves the workbook as a PDF while measuring the export duration with a Stopwatch. It reports the elapsed time for both the default and the localized scenarios, allowing developers to compare the performance impact of chart localization.
class Program
{
    // Path where generated files will be stored
    private const string OutputFolder = "Output";

    static void Main()
    {
        try
        {
            // Ensure output directory exists
            Directory.CreateDirectory(OutputFolder);

            Console.WriteLine("=== Performance test: Export large workbook with charts ===");
            Console.WriteLine();

            // Test without localization
            Console.WriteLine("Running test WITHOUT localization...");
            var timeWithoutLocalization = ExportLargeWorkbook(localize: false);
            Console.WriteLine($"Export time without localization: {timeWithoutLocalization.TotalSeconds:F2} seconds");
            Console.WriteLine();

            // Test with localization
            Console.WriteLine("Running test WITH localization (Japanese culture)...");
            var timeWithLocalization = ExportLargeWorkbook(localize: true);
            Console.WriteLine($"Export time with localization: {timeWithLocalization.TotalSeconds:F2} seconds");
            Console.WriteLine();

            // Summary
            Console.WriteLine("=== Summary ===");
            Console.WriteLine($"Without localization: {timeWithoutLocalization.TotalMilliseconds} ms");
            Console.WriteLine($"With localization   : {timeWithLocalization.TotalMilliseconds} ms");
            Console.WriteLine($"Difference          : {timeWithLocalization.TotalMilliseconds - timeWithoutLocalization.TotalMilliseconds} ms");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }

    /// <param name="localize">If true, applies Japanese localization to the workbook and chart.</param>
    /// <returns>TimeSpan representing the export duration.</returns>
    private static TimeSpan ExportLargeWorkbook(bool localize)
    {
        try
        {
            // Create a new workbook
            var workbook = new Workbook();

            // Optionally set workbook culture (affects number/date formatting, etc.)
            if (localize)
            {
                workbook.Settings.CultureInfo = new CultureInfo("ja-JP");
            }

            // Access the first worksheet
            var sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Populate a large data set (e.g., 10,000 rows, 5 columns)
            const int rows = 10000;
            const int cols = 5;
            var cells = sheet.Cells;

            // Header row
            for (int c = 0; c < cols; c++)
            {
                cells[0, c].PutValue($"Column{c + 1}");
            }

            // Random data generation
            var rand = new Random(0);
            for (int r = 1; r <= rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    // Use double values for charting
                    cells[r, c].PutValue(rand.NextDouble() * 100);
                }
            }

            // Add a column chart that uses the first two columns as series
            int chartIndex = sheet.Charts.Add(ChartType.Column, 1, cols + 1, 20, cols + 10);
            var chart = sheet.Charts[chartIndex];

            // Set data source for the chart (first column as values)
            chart.NSeries.Add($"=Data!$A$2:$A${rows + 1}", true);

            // NOTE: CategoryData property is not available in the current API version.
            // The chart will use default categories (row numbers) which is sufficient for the performance test.

            // Apply localization to chart titles if requested
            if (localize)
            {
                // Japanese strings
                chart.Title.Text = "売上高チャート"; // "Sales Chart"
                chart.Title.Font.Name = "Yu Gothic UI";

                // Axis titles
                chart.CategoryAxis.Title.Text = "日付"; // "Date"
                chart.ValueAxis.Title.Text = "金額";   // "Amount"

                // NOTE: NumberFormat property is not available in the current API version.
                // Default number formatting will be used.
            }
            else
            {
                chart.Title.Text = "Sales Chart";
                chart.CategoryAxis.Title.Text = "Date";
                chart.ValueAxis.Title.Text = "Amount";
            }

            // Prepare export options (PDF)
            var pdfOptions = new PdfSaveOptions();

            // Build output file name
            string fileName = localize ? "LargeWorkbook_Localized.pdf" : "LargeWorkbook_Default.pdf";
            string outputPath = Path.Combine(OutputFolder, fileName);

            // Measure export time
            var stopwatch = Stopwatch.StartNew();
            workbook.Save(outputPath, pdfOptions);
            stopwatch.Stop();

            return stopwatch.Elapsed;
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error during export: " + ex.Message);
            return TimeSpan.Zero;
        }
    }
}
