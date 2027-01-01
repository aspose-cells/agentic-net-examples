// Title: Set a pivot table data field to descending rank using RankLargestToSmallest in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# how to display pivot table values ranked from largest to smallest | C# set PivotField calculation type to RankLargestToSmallest with Aspose.Cells | example code for descending rank display format in an Aspose.Cells pivot table | change pivot table data field ranking to descending in a .NET workbook | Aspose.Cells pivot table rank order descending tutorial C#
// Tags: Aspose.Cells pivot table ranking format | PivotField ShowValuesSetting RankLargestToSmallest | C# set pivot field calculation type | descending rank display Aspose.Cells | PivotTable data field ranking .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample creates a workbook, adds sample data, builds a pivot table, assigns the Category column as a row field and the Value column as a data field, then configures the data field to use the RankLargestToSmallest display format for descending ranking, refreshes and calculates the pivot, and saves the result as PivotRankLargestToSmallest.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Populate sample data
        cells["A1"].Value = "Category";
        cells["B1"].Value = "Value";

        cells["A2"].Value = "Alpha";
        cells["B2"].Value = 120;

        cells["A3"].Value = "Beta";
        cells["B3"].Value = 80;

        cells["A4"].Value = "Gamma";
        cells["B4"].Value = 150;

        cells["A5"].Value = "Delta";
        cells["B5"].Value = 60;

        // Add a pivot table based on the data range
        int pivotIndex = sheet.PivotTables.Add("A1:B5", "D3", "PivotTable1");
        PivotTable pivotTable = sheet.PivotTables[pivotIndex];

        // Add the row field (Category) and the data field (Value)
        pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
        pivotTable.AddFieldToArea(PivotFieldType.Data, "Value");

        // Retrieve the data field that was added
        PivotField dataField = pivotTable.DataFields[0];

        // Set the data field display format to RankLargestToSmallest (descending ranking)
        dataField.ShowValuesSetting.CalculationType = PivotFieldDataDisplayFormat.RankLargestToSmallest;

        // Refresh the pivot cache and calculate the pivot data
        pivotTable.RefreshData();
        pivotTable.CalculateData();

        // Save the workbook with the pivot table
        workbook.Save("PivotRankLargestToSmallest.xlsx");
    }
}
