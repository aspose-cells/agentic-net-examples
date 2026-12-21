// Title: Apply an Aspose.Cells AutoFilter in C# to hide rows with dates outside the current quarter
// Common Searches: Aspose.Cells C# filter rows by current quarter date range | How to use AutoFilter to show only dates within this quarter in an Excel file with Aspose.Cells | C# code to hide rows outside the current quarter in a .xlsx workbook using Aspose.Cells | Calculate start and end dates of the current quarter for Excel filtering in .NET | Using Aspose.Cells custom criteria to filter a date column in C#
// Tags: Aspose.Cells AutoFilter custom criteria | C# current quarter date range calculation | Excel worksheet date filtering Aspose.Cells | hide rows outside quarter .NET | filter rows by date column Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ApplyQuarterDateFilter
{
    // The example loads an existing workbook (or creates a sample one), computes the start and end dates of the current quarter, defines the data area, applies an Aspose.Cells AutoFilter on the date column with GreaterOrEqual and LessOrEqual criteria for the quarter range, refreshes the filter to hide rows outside that range, and saves the result as 'FilteredOutput.xlsx'.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = "FilteredOutput.xlsx";

            Workbook workbook;

            // Load existing workbook or create a sample one
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "Data";

                // Header
                ws.Cells["A1"].PutValue("Date");
                ws.Cells["B1"].PutValue("Value");

                // Sample dates spanning several quarters
                DateTime[] sampleDates = new DateTime[]
                {
                    new DateTime(DateTime.Now.Year, 1, 15),   // Q1
                    new DateTime(DateTime.Now.Year, 4, 10),   // Q2
                    new DateTime(DateTime.Now.Year, 7, 5),    // Q3
                    new DateTime(DateTime.Now.Year, 10, 20),  // Q4
                    DateTime.Now.AddDays(-10),                // Current quarter (likely)
                    DateTime.Now.AddDays(30)                  // Current quarter (likely)
                };

                for (int i = 0; i < sampleDates.Length; i++)
                {
                    ws.Cells[i + 1, 0].PutValue(sampleDates[i]); // Column A
                    ws.Cells[i + 1, 1].PutValue(i * 10);        // Column B
                }

                Console.WriteLine("Created sample workbook with date data.");
            }

            // Work with the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Assuming column A (index 0) holds dates
            int dateColumnIndex = 0;

            // Determine current quarter start and end dates
            (DateTime quarterStart, DateTime quarterEnd) = GetCurrentQuarterDateRange();
            Console.WriteLine($"Current quarter range: {quarterStart:yyyy-MM-dd} to {quarterEnd:yyyy-MM-dd}");

            // Define the area that contains the data (including header)
            int firstRow = worksheet.Cells.MinRow;
            int lastRow = worksheet.Cells.MaxRow;
            int firstCol = worksheet.Cells.MinColumn;
            int lastCol = worksheet.Cells.MaxColumn;

            CellArea filterArea = new CellArea
            {
                StartRow = firstRow,
                StartColumn = firstCol,
                EndRow = lastRow,
                EndColumn = lastCol
            };

            try
            {
                // Apply the filter area (creates the AutoFilter object)
                worksheet.Filter(filterArea);

                // Set custom criteria: >= quarterStart AND <= quarterEnd
                worksheet.AutoFilter.Custom(dateColumnIndex, FilterOperatorType.GreaterOrEqual, quarterStart);
                worksheet.AutoFilter.Custom(dateColumnIndex, FilterOperatorType.LessOrEqual, quarterEnd);

                // Refresh the filter to apply the criteria
                worksheet.AutoFilter.Refresh();

                Console.WriteLine("Filter applied: rows outside the current quarter are hidden.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while applying filter: {ex.Message}");
                return;
            }

            // Save the filtered workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Filtered workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }

        // Returns the start (first day) and end (last day) of the current quarter
        private static (DateTime start, DateTime end) GetCurrentQuarterDateRange()
        {
            DateTime now = DateTime.Now;
            int currentQuarter = (now.Month - 1) / 3 + 1; // 1‑based quarter number

            int startMonth = (currentQuarter - 1) * 3 + 1;
            int endMonth = startMonth + 2;

            DateTime start = new DateTime(now.Year, startMonth, 1);
            DateTime end = new DateTime(now.Year, endMonth, DateTime.DaysInMonth(now.Year, endMonth));

            // Ensure only date component is used
            return (start.Date, end.Date);
        }
    }
}
