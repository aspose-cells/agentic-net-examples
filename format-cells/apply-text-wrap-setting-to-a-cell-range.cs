// Title: How to wrap text in a range of cells using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set text wrap for multiple cells in a worksheet | apply IsTextWrapped style to a cell range with Aspose.Cells .NET | auto fit rows after enabling text wrapping using Aspose.Cells | wrap long strings in Excel cells programmatically with Aspose.Cells C# | create and apply a wrapped text style to A1:C3 using Aspose.Cells
// Tags: Aspose.Cells text wrap formatting | C# set cell IsTextWrapped | apply style to multiple cells Aspose | auto fit rows for wrapped text | Excel range formatting using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a new workbook, fills the A1:C3 range with a long string, defines a style with IsTextWrapped enabled, applies this style to each cell in the range, auto‑fits the rows so the wrapped content is visible, and saves the file as WrappedTextDemo.xlsx.
class Program
{
    static void Main()
    {
        // Path to the output Excel file
        string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "WrappedTextDemo.xlsx");

        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Define the range to which text wrap will be applied (A1:C3)
        int startRow = 0;      // Row index is zero‑based (A1 -> row 0)
        int startColumn = 0;   // Column index is zero‑based (A -> column 0)
        int totalRows = 3;     // Number of rows in the range
        int totalColumns = 3;  // Number of columns in the range

        // Fill the range with long text so that wrapping can be observed
        string longText = "This is a very long piece of text that should be wrapped inside the cell when the wrap setting is enabled.";
        for (int r = startRow; r < startRow + totalRows; r++)
        {
            for (int c = startColumn; c < startColumn + totalColumns; c++)
            {
                cells[r, c].PutValue(longText);
            }
        }

        // Create a style object and enable text wrapping
        Style wrapStyle = workbook.CreateStyle();
        wrapStyle.IsTextWrapped = true;

        // Apply the style to every cell in the defined range
        for (int r = startRow; r < startRow + totalRows; r++)
        {
            for (int c = startColumn; c < startColumn + totalColumns; c++)
            {
                cells[r, c].SetStyle(wrapStyle);
            }
        }

        // Optionally autofit the rows so the wrapped text becomes visible
        for (int r = startRow; r < startRow + totalRows; r++)
        {
            worksheet.AutoFitRow(r);
        }

        // Save the workbook to the specified file
        workbook.Save(outputPath, SaveFormat.Xlsx);

        Console.WriteLine($"Workbook saved successfully to: {outputPath}");
    }
}
