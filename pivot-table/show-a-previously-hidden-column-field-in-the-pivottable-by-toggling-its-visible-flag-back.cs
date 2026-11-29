// Title: Programmatically show a hidden column field in an Aspose.Cells PivotTable using C#
// Common Searches: C# Aspose.Cells code to unhide a pivot table column field | add a removed column field back to an Aspose.Cells PivotTable | show hidden Year column in an Aspose.Cells pivot table programmatically | refresh pivot table after adding a column field with Aspose.Cells .NET | Aspose.Cells PivotTable column visibility toggle example in C#
// Tags: Aspose.Cells PivotTable column field add | C# refresh pivot table after field update | Aspose.Cells hide and show pivot column | Excel Xlsx pivot column visibility C# | programmatic pivot column unhide Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ShowHiddenPivotColumn
{
    // The sample creates a workbook, populates it with fruit, year, and amount data, and builds a PivotTable with Fruit as rows, Year as columns, and Amount as data. It hides the Year column by removing it from the ColumnFields collection, refreshes and recalculates the pivot, then restores the hidden column by adding the Year field back, refreshes again, and saves the result as ShowHiddenColumnPivot.xlsx.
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

                // -------------------------------------------------
                // Populate sample data for the pivot table
                // -------------------------------------------------
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry" };
                int[] years = { 2020, 2021 };
                int amount = 50;

                int row = 1;
                foreach (int y in years)
                {
                    foreach (string f in fruits)
                    {
                        cells[row, 0].PutValue(f);      // Fruit
                        cells[row, 1].PutValue(y);      // Year
                        cells[row, 2].PutValue(amount); // Amount
                        amount += 10;
                        row++;
                    }
                }

                // -------------------------------------------------
                // Create a pivot table based on the data range
                // -------------------------------------------------
                PivotTableCollection pivots = sheet.PivotTables;
                int lastDataRow = row; // row index after the last data row
                string dataRange = $"=Sheet1!$A$1:$C${lastDataRow}";

                // Add the pivot table at cell A12 with a name
                int pivotIndex = pivots.Add(dataRange, "A12", "PivotTable1");
                PivotTable pivot = pivots[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // -------------------------------------------------
                // Hide the column field (Year) initially by removing it
                // -------------------------------------------------
                PivotField yearField = pivot.ColumnFields[0];
                Console.WriteLine($"Initially, column field '{yearField.Name}' is present.");
                // Remove the column field to simulate hiding
                pivot.ColumnFields.RemoveAt(0);

                // Refresh and calculate to apply the change
                pivot.RefreshData();
                pivot.CalculateData();

                // -------------------------------------------------
                // Show the previously hidden column field by adding it back
                // -------------------------------------------------
                Console.WriteLine($"Before showing, column fields count: {pivot.ColumnFields.Count}");
                // Add the column field back
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");

                // Refresh and calculate again to reflect the change
                pivot.RefreshData();
                pivot.CalculateData();

                Console.WriteLine($"After showing, column fields count: {pivot.ColumnFields.Count}");

                // -------------------------------------------------
                // Save the workbook to verify the result
                // -------------------------------------------------
                string outputPath = "ShowHiddenColumnPivot.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
