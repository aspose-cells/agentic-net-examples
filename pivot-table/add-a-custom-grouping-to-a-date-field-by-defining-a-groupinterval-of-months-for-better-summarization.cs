// Title: Group a Date field by month intervals in an Aspose.Cells PivotTable using C#
// Common Searches: C# Aspose.Cells pivot table group dates by month interval | example of month‑wise date grouping with Aspose.Cells PivotTable | how to set monthly grouping for a date column in Aspose.Cells C# | using PivotGroupByType months to bucket dates in an Aspose.Cells pivot | Aspose.Cells create pivot table with date field grouped by months
// Tags: Aspose.Cells pivot table month grouping | C# date field grouping by months | PivotGroupByType months interval | Excel workbook pivot date grouping Aspose | sales data pivot table Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsDateGroupingDemo
{
    // The sample creates a workbook, fills a sheet with random sales data spanning several months, adds a PivotTable on a separate sheet, places the Date field in the row area and the Sales field in the data area, then groups the Date field by months using a one‑month interval via PivotGroupByType.Months, confirms the grouping settings, and saves the file as DateGroupingPivotDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 1. Prepare source data with a Date column
                // -------------------------------------------------
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Header
                dataSheet.Cells["A1"].PutValue("Date");
                dataSheet.Cells["B1"].PutValue("Sales");

                // Populate sample data spanning several months
                DateTime startDate = new DateTime(2023, 1, 15);
                Random rnd = new Random();
                for (int i = 0; i < 30; i++)
                {
                    // Increment by random days (1-10) to spread across months
                    startDate = startDate.AddDays(rnd.Next(1, 11));
                    dataSheet.Cells[i + 2, 0].PutValue(startDate);
                    dataSheet.Cells[i + 2, 1].PutValue(rnd.Next(100, 1000));
                }

                // -------------------------------------------------
                // 2. Add a worksheet for the pivot table
                // -------------------------------------------------
                Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");

                // Define the source range (including headers)
                string sourceRange = $"=Data!A1:B31";

                // Add the pivot table at cell A1 of the pivot sheet (obsolete overload – still functional)
                int pivotIndex = pivotSheet.PivotTables.Add(sourceRange, "A1", "SalesPivot");
                PivotTable pivotTable = pivotSheet.PivotTables[pivotIndex];

                // -------------------------------------------------
                // 3. Configure pivot fields
                // -------------------------------------------------
                // Add Date field to the Row area (field index 0)
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);
                // Add Sales field to the Data area (field index 1) as Sum
                pivotTable.AddFieldToArea(PivotFieldType.Data, 1);
                pivotTable.DataFields[0].Function = ConsolidationFunction.Sum;

                // Retrieve the added date field
                PivotField dateField = pivotTable.RowFields[0];

                // -------------------------------------------------
                // 4. Group the date field by months with an interval of 1 month
                // -------------------------------------------------
                // Use the older overload (still supported) to group by months
                dateField.GroupBy(new PivotGroupByType[] { PivotGroupByType.Months }, 1, false);

                // Verify grouping settings
                if (dateField.GroupSettings is PivotDateTimeRangeGroupSettings dateGroupSettings)
                {
                    Console.WriteLine($"Date field grouped by months with interval: {dateGroupSettings.Interval} month(s)");
                }
                else
                {
                    Console.WriteLine("Unexpected group settings type.");
                }

                // -------------------------------------------------
                // 5. Save the workbook
                // -------------------------------------------------
                string outputPath = "DateGroupingPivotDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
