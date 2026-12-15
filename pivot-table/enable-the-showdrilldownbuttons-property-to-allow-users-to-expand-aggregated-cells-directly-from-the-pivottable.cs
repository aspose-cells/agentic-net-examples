// Title: Enable drill‑down expand/collapse buttons on an Aspose.Cells PivotTable in C#
// Common Searches: C# how to show expand collapse buttons in an Aspose.Cells pivot table | Aspose.Cells enable drilldown buttons for aggregated cells in Excel | Set ShowDrill property on PivotTable using Aspose.Cells C# example | Display drill‑down buttons in Excel pivot table with Aspose.Cells library | Enable drill‑down functionality for PivotTable in Aspose.Cells C# code
// Tags: Aspose.Cells enable pivot table drilldown | C# set ShowDrill property Aspose.Cells | Aspose.Cells pivot table expand collapse buttons | Excel pivot table drilldown using Aspose.Cells | Aspose.Cells refresh calculate pivot data | C# create pivot table with Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample creates a workbook, adds sample data, builds a pivot table, assigns row and data fields, enables drill‑down by setting EnableDrilldown and ShowDrill to true, refreshes and calculates the pivot data, and saves the file as PivotTable_ShowDrill.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Populate sample data for the pivot table
            sheet.Cells["A1"].Value = "Category";
            sheet.Cells["B1"].Value = "Value";
            sheet.Cells["A2"].Value = "A";
            sheet.Cells["B2"].Value = 100;
            sheet.Cells["A3"].Value = "B";
            sheet.Cells["B3"].Value = 200;
            sheet.Cells["A4"].Value = "A";
            sheet.Cells["B4"].Value = 150;
            sheet.Cells["A5"].Value = "B";
            sheet.Cells["B5"].Value = 250;

            // Add a pivot table that uses the data range A1:B5 and place it at E3
            int pivotIndex = sheet.PivotTables.Add("A1:B5", "E3", "PivotTable1");
            PivotTable pivotTable = sheet.PivotTables[pivotIndex];

            // Configure the pivot table fields
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Value");

            // Enable drilldown and show the expand/collapse (drill) buttons
            pivotTable.EnableDrilldown = true;
            pivotTable.ShowDrill = true;

            // Refresh the data source and calculate the pivot values
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // Save the workbook to a file
            string outputPath = "PivotTable_ShowDrill.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
