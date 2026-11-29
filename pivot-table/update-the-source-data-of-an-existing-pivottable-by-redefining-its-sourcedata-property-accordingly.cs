// Title: Update a PivotTable source range to include an extra column using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# change pivot table source range to add a column | How to modify PivotTable source data programmatically with Aspose.Cells | Refresh PivotTable after updating source range in .NET | ChangeDataSource method example for expanding PivotTable range in C# | Add new field to existing PivotTable source using Aspose.Cells
// Tags: Aspose.Cells pivot source update | C# modify pivot table data source | Expand pivot source range Aspose.Cells | Refresh pivot after source change .NET | Add column to pivot source Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace UpdatePivotSourceData
{
    // The example creates a workbook with sample data, builds a PivotTable on columns A‑C, then expands its source range to include column D using the ChangeDataSource method, refreshes and recalculates the pivot, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "UpdatedPivotSource.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");
                cells["D1"].PutValue("Region"); // Extra column that will be added later

                // Sample data (first 9 rows)
                string[] fruits = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] years = { 2020, 2020, 2020, 2021, 2021, 2021, 2022, 2022, 2022 };
                double[] amounts = { 50, 60, 70, 80, 90, 100, 110, 120, 130 };
                string[] regions = { "North", "South", "East", "North", "South", "East", "North", "South", "East" };

                for (int i = 0; i < fruits.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    cells[$"A{row}"].PutValue(fruits[i]);
                    cells[$"B{row}"].PutValue(years[i]);
                    cells[$"C{row}"].PutValue(amounts[i]);
                    cells[$"D{row}"].PutValue(regions[i]); // Fill the extra column
                }

                // ------------------------------------------------------------
                // 2. Create an initial PivotTable using the first three columns (A:C).
                // ------------------------------------------------------------
                // Define the initial source range (A1:C9)
                string initialSource = "Sheet1!A1:C9";

                // Add the PivotTable at cell E2 with name "FruitPivot"
                int pivotIndex = sheet.PivotTables.Add(initialSource, "E2", "FruitPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Configure the PivotTable fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Apply a style (optional)
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the initial PivotTable
                pivot.RefreshData();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 3. Redefine the PivotTable's source data to include the fourth column (Region).
                // ------------------------------------------------------------
                // New source range now includes column D (A:D)
                string newSource = "Sheet1!A1:D9";

                // Update the source data (ChangeDataSource expects a string array in newer API versions)
                pivot.ChangeDataSource(new string[] { newSource });

                // Refresh and recalculate after changing the source
                pivot.RefreshData();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 4. Save the workbook.
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("PivotTable source data was updated from:");
                Console.WriteLine($"  Old source: {initialSource}");
                Console.WriteLine($"  New source: {newSource}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while updating the PivotTable source data:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
