// Title: Filter Excel rows to keep only dates within the current quarter using Aspose.Cells AutoFilter in C#
// Common Searches: c# aspose.cells filter rows by date range for the current quarter | how to apply GreaterOrEqual and LessOrEqual date filters with Aspose.Cells AutoFilter | exclude Excel rows that are outside a specific quarter using Aspose.Cells | set auto‑filter range programmatically in Aspose.Cells C# example | calculate start and end dates of the current quarter in C# for Excel filtering
// Tags: auto filter date range Aspose.Cells | filter rows by current quarter C# | custom date filter GreaterOrEqual Aspose.Cells | excel worksheet auto filter programmatically | calculate current quarter dates C# | exclude out‑of‑quarter rows Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample loads or creates a workbook, computes the start and end dates of the current quarter, defines an AutoFilter over the used range, applies GreaterOrEqual and LessOrEqual custom filters on the date column to retain only rows within that quarter, refreshes the filter, and saves the filtered workbook.
class Program
{
    static void Main()
    {
        const string inputPath = "InputData.xlsx";
        const string outputPath = "FilteredByCurrentQuarter.xlsx";

        try
        {
            Workbook workbook;

            // Load existing workbook or create a sample one if the file does not exist.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\".");
            }
            else
            {
                workbook = CreateSampleWorkbook();
                workbook.Save(inputPath);
                Console.WriteLine($"Sample workbook created and saved as \"{inputPath}\".");
            }

            Worksheet sheet = workbook.Worksheets[0];

            // Determine the used range.
            int maxRow = sheet.Cells.MaxDataRow;      // zero‑based index of the last row with data
            int maxCol = sheet.Cells.MaxDataColumn;   // zero‑based index of the last column with data

            // Define the column that holds dates (e.g., column A => index 0).
            const int dateColumnIndex = 0;

            // Compute the start and end dates of the current quarter.
            (DateTime quarterStart, DateTime quarterEnd) = GetCurrentQuarterRange();

            // Set the auto‑filter range (including header row) using an address string.
            string endAddress = CellsHelper.CellIndexToName(maxRow, maxCol);
            sheet.AutoFilter.Range = $"A1:{endAddress}";

            // Apply date filters to keep rows within the current quarter.
            // First filter: dates >= quarterStart
            // Second filter: dates <= quarterEnd
            // Both criteria are applied sequentially.
            try
            {
                string startStr = quarterStart.ToString("yyyy-MM-dd");
                string endStr   = quarterEnd.ToString("yyyy-MM-dd");

                sheet.AutoFilter.Custom(dateColumnIndex, FilterOperatorType.GreaterOrEqual, startStr);
                sheet.AutoFilter.Custom(dateColumnIndex, FilterOperatorType.LessOrEqual, endStr);
                sheet.AutoFilter.Refresh();
            }
            catch (Exception filterEx)
            {
                Console.WriteLine($"Filter error: {filterEx.Message}");
            }

            // Save the filtered workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Filtered workbook saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }

    private static (DateTime start, DateTime end) GetCurrentQuarterRange()
    {
        DateTime now = DateTime.Now;
        int currentQuarter = (now.Month - 1) / 3 + 1; // 1‑4

        int startMonth = (currentQuarter - 1) * 3 + 1;
        DateTime quarterStart = new DateTime(now.Year, startMonth, 1);
        DateTime quarterEnd = quarterStart.AddMonths(3).AddDays(-1); // last day of the quarter

        // Ensure the end time includes the whole day.
        quarterEnd = quarterEnd.Date.AddHours(23).AddMinutes(59).AddSeconds(59);

        return (quarterStart, quarterEnd);
    }

    private static Workbook CreateSampleWorkbook()
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        Cells cells = ws.Cells;

        // Header
        cells["A1"].PutValue("Date");
        cells["B1"].PutValue("Value");

        // Sample dates (some inside the current quarter, some outside)
        DateTime now = DateTime.Now;
        cells["A2"].PutValue(now.AddMonths(-2)); // likely inside current quarter
        cells["B2"].PutValue(100);

        cells["A3"].PutValue(now.AddMonths(-5)); // previous quarter
        cells["B3"].PutValue(200);

        cells["A4"].PutValue(now.AddMonths(1)); // next quarter
        cells["B4"].PutValue(300);

        cells["A5"].PutValue(now); // today
        cells["B5"].PutValue(400);

        return wb;
    }
}
