// Title: Hide the PivotTable field list pane in an Excel workbook using Aspose.Cells for .NET (EnableFieldList = false)
// Common Searches: Aspose.Cells C# hide pivot table field list pane before saving workbook | set EnableFieldList false for PivotTable with Aspose.Cells .NET | remove Excel pivot field list UI when generating file using Aspose.Cells | how to disable pivot table field list in Aspose.Cells C# example | Aspose.Cells hide pivot field list pane programmatically
// Tags: Aspose.Cells PivotTable EnableFieldList false | disable pivot field list pane .NET | hide Excel pivot UI using Aspose.Cells | configure PivotTable before workbook save Aspose | Aspose.Cells Xlsx pivot field list suppression

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, fills it with sample data, adds a PivotTable, disables the field list pane by setting EnableFieldList to false, refreshes and calculates the pivot, and saves the file as PivotTable_HideFieldList.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Populate sample data for the pivot table
        cells["A1"].PutValue("Fruit");
        cells["B1"].PutValue("Year");
        cells["C1"].PutValue("Amount");

        string[] fruits = { "Apple", "Banana", "Apple", "Banana", "Apple", "Banana" };
        int[] years = { 2020, 2020, 2021, 2021, 2022, 2022 };
        double[] amounts = { 50, 30, 70, 40, 90, 60 };

        for (int i = 0; i < fruits.Length; i++)
        {
            cells[i + 2, 0].PutValue(fruits[i]);   // Column A
            cells[i + 2, 1].PutValue(years[i]);   // Column B
            cells[i + 2, 2].PutValue(amounts[i]); // Column C
        }

        // Add a pivot table to the worksheet
        PivotTableCollection pivots = sheet.PivotTables;
        int pivotIndex = pivots.Add("=Sheet1!A1:C7", "E3", "MyPivot");
        PivotTable pivot = pivots[pivotIndex];

        // Configure the pivot fields
        pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
        pivot.AddFieldToArea(PivotFieldType.Column, "Year");
        pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

        // Hide the field list pane (field list is the UI pane that appears in Excel)
        // The property to control this is EnableFieldList; setting it to false hides the pane.
        pivot.EnableFieldList = false;

        // Refresh data and calculate the pivot table
        pivot.RefreshData();
        pivot.CalculateData();

        // Save the workbook
        string outputPath = "PivotTable_HideFieldList.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved to {outputPath}");
    }
}
