// Title: Apply a custom number format to column C with a two‑row offset using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# apply custom number format to column starting at row 3 | How to offset a range and set number format in Aspose.Cells .NET | Apply red negative number format to a column after skipping rows with Aspose.Cells | Create and style an offset range in Excel using Aspose.Cells C# | Set custom number format for a column range using StyleFlag in Aspose.Cells
// Tags: custom number format Aspose.Cells C# | offset range styling Aspose.Cells | StyleFlag NumberFormat Aspose.Cells | apply number format to column C Aspose.Cells | Excel custom format red negative Aspose.Cells

using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

// The example creates a workbook, fills column C with numeric values, defines an offset range that starts at C3, builds a custom number format "#,##0.00;[Red]-#,##0.00", applies only the number‑format part via StyleFlag, and saves the file as FormattedColumnC.xlsx.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // -----------------------------------------------------------------
            // 2. Populate column C (index 2) with sample numeric data.
            // -----------------------------------------------------------------
            const int originalRowCount = 10; // number of rows in the original range
            for (int i = 0; i < originalRowCount; i++)
            {
                // Put some decimal numbers so the custom format effect is visible
                worksheet.Cells[i, 2].PutValue((i + 1) * 123.456);
            }

            // -----------------------------------------------------------------
            // 3. Define the original range (C1:C10) and offset it by two rows.
            //    Original range: startRow = 0, startColumn = 2, rows = 10, cols = 1
            //    Offset range:   startRow = 2 (C3), same column, same size.
            // -----------------------------------------------------------------
            int originalStartRow = 0;
            int originalStartColumn = 2; // Column C (0‑based index)
            int totalRows = originalRowCount;
            int totalColumns = 1;
            int offsetRows = 2;

            int offsetStartRow = originalStartRow + offsetRows;

            // Create the offset range object (fully qualified to avoid ambiguity)
            AsposeRange offsetRange = worksheet.Cells.CreateRange(offsetStartRow, originalStartColumn, totalRows, totalColumns);

            // -----------------------------------------------------------------
            // 4. Create a custom number format style.
            //    Example format: "#,##0.00;[Red]-#,##0.00"
            //    Positive numbers: normal, Negative numbers: red.
            // -----------------------------------------------------------------
            Style customStyle = workbook.CreateStyle();
            customStyle.Custom = "#,##0.00;[Red]-#,##0.00";

            // Apply only the number format part of the style.
            StyleFlag styleFlag = new StyleFlag { NumberFormat = true };

            // Apply the custom style to the offset range (covers column C after the offset).
            offsetRange.ApplyStyle(customStyle, styleFlag);

            // -----------------------------------------------------------------
            // 5. Save the workbook to a file.
            // -----------------------------------------------------------------
            const string outputPath = "FormattedColumnC.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Custom number format applied to column C (offset by 2 rows). Workbook saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Any unexpected errors are written to the error stream.
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}
