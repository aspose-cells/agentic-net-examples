using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ClearPivotFieldGroupsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] fruits = { "Apple", "Banana", "Apple", "Banana", "Cherry", "Apple", "Cherry", "Banana", "Cherry" };
                int[] years =   { 2020, 2020, 2021, 2021, 2020, 2021, 2020, 2021, 2020 };
                double[] amounts = { 50, 60, 70, 80, 90, 100, 110, 120, 130 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 1, 0].PutValue(fruits[i]);   // Fruit column
                    cells[i + 1, 1].PutValue(years[i]);   // Year column
                    cells[i + 1, 2].PutValue(amounts[i]); // Amount column
                }

                // Add a pivot table based on the data range A1:C10
                PivotTableCollection pivots = sheet.PivotTables;
                var options = new PivotTableCreateOptions(); // default options
                // E5 corresponds to row 4, column 4 (zero‑based indices)
                PivotTable pivot = pivots.Add("=Sheet1!A1:C10", 4, 4, options);

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Group the Year column field by an interval of 1 (creates a grouped field)
                PivotField columnField = pivot.ColumnFields[0];
                columnField.GroupBy(1.0, true); // obsolete overload retained for demonstration

                // Remove all custom groupings from the Year field.
                // The ClearAllGroups method is not available in this version; using GroupBy with zero interval to reset.
                columnField.GroupBy(0, false);

                // Refresh the pivot cache to reflect changes
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Save the workbook
                string outputPath = "ClearAllGroupsDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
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