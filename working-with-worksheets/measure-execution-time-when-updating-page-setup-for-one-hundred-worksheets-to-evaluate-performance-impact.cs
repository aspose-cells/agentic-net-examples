using System;
using System.Diagnostics;
using Aspose.Cells;

namespace PageSetupPerformanceDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (contains one default worksheet)
                Workbook workbook = new Workbook();

                // Ensure we have exactly 100 worksheets
                const int totalSheets = 100;
                // Add additional worksheets if needed
                for (int i = workbook.Worksheets.Count; i < totalSheets; i++)
                {
                    // Name the sheet for easier identification (optional)
                    workbook.Worksheets.Add($"Sheet{i + 1}");
                }

                Console.WriteLine($"Workbook initialized with {workbook.Worksheets.Count} worksheets.");

                // Start measuring time
                Stopwatch stopwatch = Stopwatch.StartNew();

                // Update PageSetup for each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    PageSetup pageSetup = sheet.PageSetup;

                    // Example page setup changes
                    pageSetup.Orientation = PageOrientationType.Landscape;
                    pageSetup.PaperSize = PaperSizeType.PaperA4;

                    // Set margins (in inches)
                    pageSetup.LeftMargin = 0.5;
                    pageSetup.RightMargin = 0.5;
                    pageSetup.TopMargin = 0.5;
                    pageSetup.BottomMargin = 0.5;

                    // Optional: define a print area covering the first 50 rows and 10 columns
                    pageSetup.PrintArea = "$A$1:$J$50";

                    // Optional: set title rows/columns
                    pageSetup.PrintTitleRows = "$1:$2";
                    pageSetup.PrintTitleColumns = "$A:$B";
                }

                // Stop measuring time
                stopwatch.Stop();

                Console.WriteLine($"Updating PageSetup for {totalSheets} worksheets took {stopwatch.Elapsed.TotalMilliseconds} ms.");

                // Save the workbook to verify changes (optional)
                string outputPath = "PageSetupPerformance.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");

                // Clean up
                workbook.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}