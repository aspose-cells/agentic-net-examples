// Title: How to group a PivotTable date field by year and month using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# group pivot table row date by year and month | Create hierarchical date grouping in an Excel pivot with Aspose.Cells API | Group PivotField by years then months in C# using Aspose.Cells | Generate an Excel pivot table with a date hierarchy in .NET | C# code to add year/month grouping to a pivot table date field with Aspose.Cells
// Tags: Aspose.Cells pivot table date grouping | C# PivotField GroupBy years months | Excel pivot hierarchical date fields Aspose.Cells | Aspose.Cells generate pivot table with date hierarchy | C# group pivot row field by year month

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotDateGroupDemo
{
    // The example creates a workbook, fills it with sample order data spanning multiple years, adds a pivot table with OrderDate in the row area, then uses PivotField.GroupBy to group the date field hierarchically by years and months, refreshes and calculates the pivot, and saves the file as PivotDateGroupDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("OrderDate");
                cells["B1"].PutValue("Category");
                cells["C1"].PutValue("Amount");

                // Sample data spanning multiple years and months
                DateTime[] dates = new DateTime[]
                {
                    new DateTime(2021, 1, 15),
                    new DateTime(2021, 2, 20),
                    new DateTime(2021, 3, 5),
                    new DateTime(2022, 1, 10),
                    new DateTime(2022, 2, 25),
                    new DateTime(2022, 3, 30),
                    new DateTime(2023, 1, 12),
                    new DateTime(2023, 2, 18),
                    new DateTime(2023, 3, 22)
                };

                string[] categories = { "Electronics", "Clothing", "Furniture" };
                Random rnd = new Random();

                for (int i = 0; i < dates.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    cells[$"A{row}"].PutValue(dates[i]);
                    cells[$"B{row}"].PutValue(categories[i % categories.Length]);
                    cells[$"C{row}"].PutValue(rnd.Next(100, 1000));
                }

                // -----------------------------------------------------------------
                // 2. Add a pivot table based on the data range.
                // -----------------------------------------------------------------
                // Define the source data range (A1:C10)
                string sourceData = $"=Sheet1!A1:C{dates.Length + 1}";
                // Destination top‑left cell for the pivot table
                string destination = "E3";

                int pivotIndex = sheet.PivotTables.Add(sourceData, destination, "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields:
                // - OrderDate to Row area (will be grouped)
                // - Category to Column area
                // - Amount to Data area (Sum)
                pivot.AddFieldToArea(PivotFieldType.Row, "OrderDate");
                pivot.AddFieldToArea(PivotFieldType.Column, "Category");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Set the aggregation function for the data field (Sum is default)
                pivot.DataFields[0].Function = ConsolidationFunction.Sum;

                // -----------------------------------------------------------------
                // 3. Group the date field by Year and then by Month.
                // -----------------------------------------------------------------
                // The date field is the first row field we added.
                PivotField dateField = pivot.RowFields[0];

                // Define the hierarchical groups: Year first, then Month.
                PivotGroupByType[] groups = new PivotGroupByType[]
                {
                    PivotGroupByType.Years,
                    PivotGroupByType.Months
                };

                // Interval = 0 means automatic; newField = true creates a new grouped field.
                dateField.GroupBy(groups, 0, true);

                // -----------------------------------------------------------------
                // 4. Refresh and calculate the pivot table.
                // -----------------------------------------------------------------
                pivot.RefreshData();   // Refreshes the underlying cache
                pivot.CalculateData(); // Calculates the pivot data

                // -----------------------------------------------------------------
                // 5. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "PivotDateGroupDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
