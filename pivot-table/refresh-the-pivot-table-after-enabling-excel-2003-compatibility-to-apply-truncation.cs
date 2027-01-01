// Title: Refresh a PivotTable after setting Excel 2003 compatibility to truncate long text using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# how to refresh a pivot table after enabling Excel 2003 compatibility | truncate pivot table field values longer than 255 characters with Aspose.Cells | use IsExcel2003Compatible and recalculate pivot cache in C# example | RefreshData and CalculateData for pivot tables in Aspose.Cells .NET | enable Excel 2003 compatibility for pivot tables and apply truncation in C#
// Tags: Aspose.Cells pivot table refresh data | Excel 2003 compatibility pivot truncation | IsExcel2003Compatible property C# | pivot cache string length limit Aspose.Cells | C# create pivot table with long text

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace Pivot2003CompatibilityDemo
{
    // The example creates a workbook, adds source data containing a 300‑character description, builds a pivot table, explicitly enables Excel 2003 compatibility (which truncates strings over 255 characters), refreshes and calculates the pivot table to apply the truncation, and saves the result as Pivot2003Compatibility.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 1. Prepare source data with a string longer than 255 characters
                // -------------------------------------------------
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Header row
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("Description");

                // Row 2 – short description
                dataSheet.Cells["A2"].PutValue("Item1");
                dataSheet.Cells["B2"].PutValue("Short description");

                // Row 3 – long description (exceeds 255 characters)
                dataSheet.Cells["A3"].PutValue("Item2");
                string longText = new string('X', 300); // 300 characters
                dataSheet.Cells["B3"].PutValue(longText);

                // -------------------------------------------------
                // 2. Add a pivot table based on the source data
                // -------------------------------------------------
                Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");
                // Define the source range (including headers)
                string sourceRange = "A1:B3";
                // Destination cell for the pivot table
                string destinationCell = "A5";

                int pivotIndex = pivotSheet.PivotTables.Add(sourceRange, destinationCell, "PivotTable1");
                PivotTable pivotTable = pivotSheet.PivotTables[pivotIndex];

                // Add fields: Category as Row, Description as Data (count)
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);      // Column A – Category
                pivotTable.AddFieldToArea(PivotFieldType.Data, 1);     // Column B – Description

                // -------------------------------------------------
                // 3. Enable Excel 2003 compatibility (truncates strings >255 chars)
                // -------------------------------------------------
                // The default is true, but we set it explicitly for clarity.
                pivotTable.IsExcel2003Compatible = true;

                // -------------------------------------------------
                // 4. Refresh and calculate the pivot table so that truncation takes effect
                // -------------------------------------------------
                // RefreshData pulls the source data into the pivot cache.
                // CalculateData computes the results and writes them to the worksheet.
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // -------------------------------------------------
                // 5. Save the workbook
                // -------------------------------------------------
                string outputPath = "Pivot2003Compatibility.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Pivot table refreshed with Excel 2003 compatibility enabled.");
                Console.WriteLine("The long description should be truncated to 255 characters in the pivot cache.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
