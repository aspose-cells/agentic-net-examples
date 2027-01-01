using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDateGrouping
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 1. Prepare sample data with a Date column and a Value column
                // -------------------------------------------------
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Header
                dataSheet.Cells["A1"].PutValue("Date");
                dataSheet.Cells["B1"].PutValue("Amount");

                // Populate dates spanning several months and random amounts
                DateTime startDate = new DateTime(2023, 1, 15);
                Random rnd = new Random();
                for (int i = 0; i < 20; i++)
                {
                    // Increment month every 3 rows to have multiple entries per month
                    DateTime curDate = startDate.AddMonths(i / 3);
                    dataSheet.Cells[i + 2, 0].PutValue(curDate);
                    dataSheet.Cells[i + 2, 1].PutValue(rnd.Next(100, 1000));
                }

                // -------------------------------------------------
                // 2. Add a worksheet for the pivot table
                // -------------------------------------------------
                Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");

                // Define the source range for the pivot table (including headers)
                string sourceRange = $"=Data!A1:B{21}"; // 20 data rows + header

                // Create the pivot table using the non‑obsolete overload
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior (equivalent to the obsolete method)
                    IsXlsClassic = true
                };
                PivotTable pivotTable = pivotSheet.PivotTables.Add(sourceRange, 0, 0, options);

                // -------------------------------------------------
                // 3. Configure the pivot fields
                // -------------------------------------------------
                // Add the Date field to the Row area (field index 0)
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);
                PivotField dateField = pivotTable.RowFields[0];

                // Add the Amount field to the Data area (field index 1)
                pivotTable.AddFieldToArea(PivotFieldType.Data, 1);
                PivotField amountField = pivotTable.DataFields[0];
                // Default function is Sum; explicit setting is optional
                // amountField.Function = SubtotalType.Sum; // Removed due to API differences

                // -------------------------------------------------
                // 4. Group the Date field by months with a custom interval (e.g., 3 months)
                // -------------------------------------------------
                // Define the grouping range (start and end dates covering the data)
                DateTime groupStart = startDate;
                DateTime groupEnd = startDate.AddMonths(12); // cover a year for safety

                // Group by months with an interval of 3
                dateField.GroupBy(groupStart, groupEnd, new PivotGroupByType[] { PivotGroupByType.Months }, 3, false);

                // Retrieve the group settings to verify the interval
                PivotDateTimeRangeGroupSettings groupSettings =
                    (PivotDateTimeRangeGroupSettings)dateField.GroupSettings;
                Console.WriteLine($"Date field grouped by months with an interval of {groupSettings.Interval} month(s).");

                // -------------------------------------------------
                // 5. Refresh the pivot table to apply grouping
                // -------------------------------------------------
                // Refresh the underlying cache and calculate data
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // -------------------------------------------------
                // 6. Save the workbook
                // -------------------------------------------------
                string outputPath = "PivotDateGroupingMonths.xlsx";

                // Ensure the directory exists (prevents FileNotFoundException on invalid paths)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath)) ?? string.Empty;
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}