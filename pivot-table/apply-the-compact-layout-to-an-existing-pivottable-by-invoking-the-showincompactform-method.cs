// Title: Apply Compact Layout to a PivotTable in Aspose.Cells for .NET (C#) Using ShowInCompactForm
// Common Searches: Aspose.Cells C# ShowInCompactForm example for pivot tables | How to set a pivot table to compact layout programmatically with Aspose.Cells | C# code to enable compact view of an Excel pivot table using Aspose | Apply compact layout to an existing pivot table in a .xlsx file with Aspose.Cells | Using ShowInCompactForm to format pivot tables in .NET applications
// Tags: Aspose.Cells ShowInCompactForm API | compact pivot table formatting .NET | C# pivot table layout customization Aspose | Excel workbook compact view pivot Aspose.Cells | programmatic pivot table compact form C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample creates a workbook, adds sample data, builds a pivot table, assigns row and data fields, invokes ShowInCompactForm to switch the pivot to compact layout, refreshes and calculates the pivot, and saves the result as PivotTable_CompactForm.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the default worksheet for source data
            Workbook workbook = new Workbook();
            Worksheet dataSheet = workbook.Worksheets[0];
            dataSheet.Name = "Data";

            // Populate sample data for the pivot table
            dataSheet.Cells["A1"].PutValue("Category");
            dataSheet.Cells["B1"].PutValue("Product");
            dataSheet.Cells["C1"].PutValue("Sales");

            dataSheet.Cells["A2"].PutValue("Electronics");
            dataSheet.Cells["B2"].PutValue("Laptop");
            dataSheet.Cells["C2"].PutValue(1200);

            dataSheet.Cells["A3"].PutValue("Electronics");
            dataSheet.Cells["B3"].PutValue("Phone");
            dataSheet.Cells["C3"].PutValue(800);

            dataSheet.Cells["A4"].PutValue("Furniture");
            dataSheet.Cells["B4"].PutValue("Chair");
            dataSheet.Cells["C4"].PutValue(150);

            dataSheet.Cells["A5"].PutValue("Furniture");
            dataSheet.Cells["B5"].PutValue("Table");
            dataSheet.Cells["C5"].PutValue(300);

            // Add a new worksheet that will host the pivot table
            Worksheet pivotSheet = workbook.Worksheets.Add("PivotTable");

            // Create the pivot table
            PivotTableCollection pivotTables = pivotSheet.PivotTables;
            int pivotIndex = pivotTables.Add("=Data!A1:C5", "A3", "PivotTable1");
            PivotTable pivot = pivotTables[pivotIndex];

            // Add fields to the pivot table
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Row, "Product");
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Apply the Compact layout
            pivot.ShowInCompactForm();

            // Refresh data and calculate the pivot table
            pivot.RefreshData();
            pivot.CalculateData();

            // Save the workbook
            string outputPath = "PivotTable_CompactForm.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
