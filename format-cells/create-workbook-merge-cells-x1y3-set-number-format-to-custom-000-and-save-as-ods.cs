// Title: Create an ODS workbook, merge cells X1:Y3, and apply a custom currency number format with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# merge cells X1 to Y3 and format as Euro currency | how to save a merged cell range as an ODS file using Aspose.Cells for .NET | apply custom number format '#,##0.00 €' to merged cells in Aspose.Cells C# example | sample code for creating an ODS workbook with merged cells and custom currency format in C#
// Tags: merge cells X1:Y3 Aspose.Cells C# | custom Euro currency number format Aspose.Cells | save workbook as ODS Aspose.Cells .NET | apply style to merged range Aspose.Cells | set custom number format on merged cells C#

using System;
using Aspose.Cells;

// The example creates a new workbook, merges the range X1:Y3 on the first worksheet, applies the custom number format '#,##0.00 €' to the top‑left cell of the merged area, inserts a numeric value to demonstrate the formatting, and saves the result as an ODS file using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Define the start row/column (zero‑based) for the range X1:Y3
            // Column X -> index 23, Column Y -> index 24
            int startRow = 0;      // Row 1
            int startColumn = 23;  // Column X
            int totalRows = 3;     // Rows 1‑3
            int totalColumns = 2;  // Columns X and Y

            // Merge the cells X1:Y3
            sheet.Cells.Merge(startRow, startColumn, totalRows, totalColumns);

            // Apply a custom number format '#,##0.00 €' to the merged cell
            // The style is set on the top‑left cell of the merged range
            Style style = sheet.Cells[startRow, startColumn].GetStyle();
            style.Custom = "#,##0.00 €";
            sheet.Cells[startRow, startColumn].SetStyle(style);

            // Optionally put a numeric value to see the format in action
            sheet.Cells[startRow, startColumn].PutValue(12345.678);

            // Save the workbook as an ODS file
            string outputPath = "MergedCells.ods";
            workbook.Save(outputPath, SaveFormat.Ods);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
