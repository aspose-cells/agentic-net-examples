// Title: Hide a PivotTable field list pane in an Aspose.Cells workbook with C#
// Common Searches: Aspose.Cells C# hide pivot table field list before saving workbook | set EnableFieldList false for PivotTable using Aspose.Cells .NET | disable pivot field list pane in generated Excel file with Aspose.Cells | C# code to remove PivotTable field list UI in Aspose.Cells workbook | how to prevent pivot field list from showing in Aspose.Cells output
// Tags: Aspose.Cells PivotTable EnableFieldList property | C# hide pivot field list pane | Excel workbook save without pivot field list | Aspose.Cells disable pivot UI element | PivotTable field list visibility .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace HidePivotFieldListDemo
{
    // The example creates a workbook, adds sample data, builds a PivotTable, disables its field list pane by setting EnableFieldList to false, refreshes and calculates the pivot, and saves the file as HiddenFieldListPivot.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the pivot table
                Cells cells = sheet.Cells;
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] fruits = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] years = { 2020, 2020, 2020, 2021, 2021, 2021, 2022, 2022, 2022 };
                int[] amounts = { 50, 60, 70, 80, 90, 100, 110, 120, 130 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 2, 0].PutValue(fruits[i]);   // Column A
                    cells[i + 2, 1].PutValue(years[i]);   // Column B
                    cells[i + 2, 2].PutValue(amounts[i]); // Column C
                }

                // Add a pivot table to the worksheet
                // Source range: A1:C10 (including header row)
                // Destination top‑left cell: E3
                // Pivot table name: "SalesPivot"
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C10", "E3", "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Hide the field list pane (the property is named EnableFieldList in Aspose.Cells)
                pivot.EnableFieldList = false;

                // Refresh and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook
                string outputPath = "HiddenFieldListPivot.xlsx";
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
