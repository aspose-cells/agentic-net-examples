// Title: Enable multiple filter selections per field in an Aspose.Cells PivotTable with C#
// Common Searches: Aspose.Cells C# set AllowMultipleFiltersPerField true for pivot table | C# code to allow selecting multiple items in pivot table filter using Aspose.Cells | How to configure Aspose.Cells PivotTable to support multiple filters per field | Programmatically enable multi-select filters in Aspose.Cells pivot tables | Aspose.Cells PivotTable multiple filter dropdown example in C#
// Tags: Aspose.Cells AllowMultipleFiltersPerField API | C# pivot table multi-select filter | Aspose.Cells create pivot table with multiple filters | Excel pivot table multiple filter selection via Aspose.Cells | Aspose.Cells pivot table filter configuration C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace EnableMultipleFiltersDemo
{
    // The example creates a workbook, fills it with sample data, adds a pivot table, sets the AllowMultipleFiltersPerField property to true to enable multi‑select filter dropdowns, defines row, column, and data fields, applies a style, refreshes the pivot, and saves the file as EnableMultipleFiltersDemo.xlsx.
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

                // Populate sample data for the pivot table
                // Header row
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Data rows
                string[] fruits = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                int[] years = { 2020, 2021, 2022 };
                Random rnd = new Random();

                int row = 2;
                for (int i = 0; i < 30; i++)
                {
                    cells[$"A{row}"].PutValue(fruits[rnd.Next(fruits.Length)]);
                    cells[$"B{row}"].PutValue(years[rnd.Next(years.Length)]);
                    cells[$"C{row}"].PutValue(rnd.Next(50, 200));
                    row++;
                }

                // Define the source range for the pivot table
                string sourceRange = $"=Sheet1!A1:C{row - 1}";

                // Add a pivot table to the worksheet
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add(sourceRange, "E3", "FruitPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Enable multiple filters per field (the modern property)
                // This allows the user to select multiple items in a filter dropdown.
                pivot.AllowMultipleFiltersPerField = true;

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Optional: set a style for better visual appearance
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the pivot table data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook to a file in the same directory as the executable
                string outputPath = "EnableMultipleFiltersDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("PivotTable property 'AllowMultipleFiltersPerField' has been set to true.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
