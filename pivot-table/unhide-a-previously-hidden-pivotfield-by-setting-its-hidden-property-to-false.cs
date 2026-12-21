// Title: Programmatically unhide a hidden PivotField in an Aspose.Cells PivotTable using C#
// Common Searches: Aspose.Cells C# code to show a hidden row field in a pivot table | Set PivotField ShowAllItems to true with Aspose.Cells for .NET | How to unhide a pivot table field after hiding it using Aspose.Cells API | Refresh pivot cache after changing field visibility in an Aspose.Cells workbook | C# example for toggling visibility of a PivotField in an Excel file with Aspose.Cells
// Tags: Aspose.Cells PivotField ShowAllItems | C# unhide pivot table row field | refresh pivot cache Aspose.Cells | pivot table field visibility control | save workbook as xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace UnhidePivotFieldDemo
{
    // This example creates a workbook, adds sample data, builds a PivotTable, hides the 'Category' row field by setting ShowAllItems to false, then unhides it by resetting ShowAllItems to true, refreshes the pivot cache, recalculates the data, and saves the result as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Sales");

                // Sample data
                string[,] data = new string[,]
                {
                    { "Fruit", "2020", "120" },
                    { "Fruit", "2021", "150" },
                    { "Vegetable", "2020", "80" },
                    { "Vegetable", "2021", "95" },
                    { "Grain", "2020", "60" },
                    { "Grain", "2021", "70" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    cells[i + 1, 0].PutValue(data[i, 0]);                 // Category
                    cells[i + 1, 1].PutValue(int.Parse(data[i, 1]));    // Year
                    cells[i + 1, 2].PutValue(double.Parse(data[i, 2])); // Sales
                }

                // -----------------------------------------------------------------
                // 2. Add a PivotTable based on the data range
                // -----------------------------------------------------------------
                string sourceData = "=Sheet1!$A$1:$C$7";

                // Use the non‑obsolete overload that returns a PivotTable object
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior (equivalent to the old Add overload)
                    IsXlsClassic = true
                };
                PivotTable pivotTable = sheet.PivotTables.Add(sourceData, 4, 4, options); // E5 => row 4, column 4

                // Add fields to the PivotTable
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Apply a simple style
                pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // -----------------------------------------------------------------
                // 3. Hide the Row field ("Category") initially
                // -----------------------------------------------------------------
                PivotField rowField = pivotTable.RowFields[0];
                Console.WriteLine($"Initially, Row field \"{rowField.Name}\" ShowAllItems = {rowField.ShowAllItems}");

                // Hide the field by disabling the display of all items
                rowField.ShowAllItems = false;
                Console.WriteLine($"After hiding, Row field \"{rowField.Name}\" ShowAllItems = {rowField.ShowAllItems}");

                // Refresh the PivotTable to reflect the hidden state
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // -----------------------------------------------------------------
                // 4. Unhide the previously hidden PivotField by setting ShowAllItems = true
                // -----------------------------------------------------------------
                rowField.ShowAllItems = true;
                Console.WriteLine($"After unhiding, Row field \"{rowField.Name}\" ShowAllItems = {rowField.ShowAllItems}");

                // Refresh again so the change appears in the sheet
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "UnhidePivotFieldDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\". Open it to verify that the \"Category\" row field is visible.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
