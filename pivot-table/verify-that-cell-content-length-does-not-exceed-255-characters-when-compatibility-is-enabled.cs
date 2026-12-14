// Title: Check pivot table cell length does not exceed 255 characters with Excel 2003 compatibility using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# how to enforce 255‑character limit on pivot table data when Excel 2003 compatibility is enabled | verify pivot table cell content length in a .NET workbook with IsExcel2003Compatible set to true | C# example to detect oversized pivot data cells using Aspose.Cells | ensure long text fields in a pivot table truncate to 255 characters in Excel 2003 mode with Aspose | Aspose.Cells pivot table compatibility check for long description values
// Tags: pivot table 255 character limit Aspose.Cells | Excel 2003 compatibility mode pivot table C# | validate pivot data length Aspose.Cells | IsExcel2003Compatible usage Aspose.Cells | C# check pivot table cell content size

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotCompatibilityCheck
{
    // The example creates a workbook, adds a product description longer than 255 characters, builds a pivot table on a separate sheet, enables Excel 2003 compatibility (IsExcel2003Compatible = true), refreshes and calculates the pivot, then reads the first data cell from the pivot's DataBodyRange, measures its string length, and reports whether it exceeds the 255‑character limit before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output workbook
            const string outputPath = "PivotCompatibilityDemo.xlsx";

            // Create a new workbook and get the first worksheet (source data)
            Workbook workbook = new Workbook();
            Worksheet dataSheet = workbook.Worksheets[0];
            dataSheet.Name = "Data";

            // Populate header row
            dataSheet.Cells["A1"].Value = "Product";
            dataSheet.Cells["B1"].Value = "Description";

            // Add a product with a description longer than 255 characters
            string longDescription = new string('X', 300); // 300 characters
            dataSheet.Cells["A2"].Value = "ProductLong";
            dataSheet.Cells["B2"].Value = longDescription;

            // Add a second product with a short description (for control)
            dataSheet.Cells["A3"].Value = "ProductShort";
            dataSheet.Cells["B3"].Value = "Short description";

            // Add a pivot table on a new worksheet
            Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");
            // The source range includes the header and both data rows
            int pivotIndex = pivotSheet.PivotTables.Add("=Data!A1:B3", "A5", "ProductPivot");
            PivotTable pivotTable = pivotSheet.PivotTables[pivotIndex];

            // Configure the pivot table: Product as row field, Description as data field
            pivotTable.AddFieldToArea(PivotFieldType.Row, 0);      // Column 0 -> Product
            pivotTable.AddFieldToArea(PivotFieldType.Data, 1);    // Column 1 -> Description

            // Ensure compatibility mode is enabled (true = Excel 2003 compatible)
            pivotTable.IsExcel2003Compatible = true;

            // Refresh and calculate the pivot table
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // After calculation, the pivot data area contains the aggregated description.
            // Retrieve the first cell of the data body range to verify its length.
            CellArea dataBody = pivotTable.DataBodyRange;
            if (dataBody.StartRow <= dataBody.EndRow && dataBody.StartColumn <= dataBody.EndColumn)
            {
                // Typically the first data cell is at (StartRow, StartColumn)
                Cell pivotDataCell = pivotSheet.Cells[dataBody.StartRow, dataBody.StartColumn];
                string cellText = pivotDataCell.StringValue ?? string.Empty;
                int length = cellText.Length;

                Console.WriteLine("Pivot data cell value:");
                Console.WriteLine(cellText);
                Console.WriteLine($"Length of cell content: {length}");

                if (length > 255)
                {
                    Console.WriteLine("ERROR: Cell content exceeds 255 characters despite Excel 2003 compatibility being enabled.");
                }
                else
                {
                    Console.WriteLine("SUCCESS: Cell content length is within the 255‑character limit as expected.");
                }
            }
            else
            {
                Console.WriteLine("The pivot table does not contain any data cells to verify.");
            }

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}
