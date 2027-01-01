// Title: Add a thick red left border to column T in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to set a red left border on an entire column | apply a custom style with only left border to column T using Aspose.Cells | Aspose.Cells .NET create StyleFlag for borders and apply to a column | set thick red left border for column T in generated Excel file with C# | Aspose.Cells column formatting apply style to whole column without affecting other cells
// Tags: apply left border style Aspose.Cells | column T formatting Excel Aspose.Cells | StyleFlag borders only .NET | thick red border Excel C# | create custom cell style Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a workbook, defines a style that contains a thick red left border, uses a StyleFlag to limit the operation to border settings, and applies the style to the entire column T (index 19). A header cell is added for visual confirmation, and the workbook is saved as an XLSX file.
class Program
{
    static void Main()
    {
        // Initialize a new workbook
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Create a new style
        Style leftBorderStyle = workbook.CreateStyle();

        // Set the left border to a thick red line
        leftBorderStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thick;
        leftBorderStyle.Borders[BorderType.LeftBorder].Color = Color.Red;

        // Create a StyleFlag to indicate that only border settings should be applied
        StyleFlag flag = new StyleFlag();
        flag.Borders = true;

        // Column T is the 20th column (zero‑based index 19)
        int columnIndex = 19;

        // Apply the style to the entire column
        worksheet.Cells.Columns[columnIndex].ApplyStyle(leftBorderStyle, flag);

        // Optional: put a header in the first cell of column T to visualize the border
        worksheet.Cells[0, columnIndex].PutValue("Header T");

        // Save the workbook
        string outputPath = "ColumnT_RedLeftBorder.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);

        Console.WriteLine($"Workbook saved to '{outputPath}'. Column T now has a red left border.");
    }
}
