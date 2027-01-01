// Title: Clear all page fields from a PivotTable using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# remove all page filters from a PivotTable | how to clear pivot table page fields programmatically with Aspose.Cells | C# code to delete page fields in an Aspose.Cells PivotTable | reset page area of a PivotTable using Aspose.Cells .NET API | clear PivotTable.PageFields collection in C# Aspose.Cells example
// Tags: Aspose.Cells remove all page fields from PivotTable C# | PivotTable.PageFields.Clear method example | delete pivot table page filters using Aspose.Cells | reset page area of PivotTable in .NET | C# workbook save after pivot page field removal

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotClearPageFields
{
    // The example creates a workbook, fills it with sample data, adds a PivotTable on range A1:C5, assigns a page field for the Region column, displays the page fields count, clears all page fields via pivot.PageFields.Clear(), refreshes and recalculates the pivot, and saves the workbook as PivotTable_ClearedPageFields.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the pivot table
                // Header row
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Region");
                sheet.Cells["C1"].PutValue("Sales");

                // Data rows
                sheet.Cells["A2"].PutValue("P1");
                sheet.Cells["B2"].PutValue("North");
                sheet.Cells["C2"].PutValue(1200);

                sheet.Cells["A3"].PutValue("P2");
                sheet.Cells["B3"].PutValue("South");
                sheet.Cells["C3"].PutValue(850);

                sheet.Cells["A4"].PutValue("P1");
                sheet.Cells["B4"].PutValue("East");
                sheet.Cells["C4"].PutValue(950);

                sheet.Cells["A5"].PutValue("P2");
                sheet.Cells["B5"].PutValue("West");
                sheet.Cells["C5"].PutValue(670);

                // Add a pivot table based on the data range A1:C5
                // Destination cell for the pivot table is E3
                int pivotIndex = sheet.PivotTables.Add("A1:C5", "E3", "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");
                pivot.AddFieldToArea(PivotFieldType.Page, "Region"); // This creates a page field

                // Display page fields count before clearing
                Console.WriteLine($"Page fields count before clearing: {pivot.PageFields.Count}");

                // Clear all page fields using the Clear method of the PageFields collection
                pivot.PageFields.Clear();

                // Verify that page fields have been removed
                Console.WriteLine($"Page fields count after clearing: {pivot.PageFields.Count}");

                // Refresh and calculate data to ensure the pivot table is consistent after modification
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook to verify the result
                string outputPath = "PivotTable_ClearedPageFields.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
