// Title: How to apply a thin red left border style to column T in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set thin red left border on column T | Apply left border style to an entire column with Aspose.Cells .NET | Create a style with only a left border using Aspose.Cells in C# | Use StyleFlag to apply border settings only in Aspose.Cells | Set red left border for column T in generated Excel file with Aspose.Cells
// Tags: Aspose.Cells left border styling C# | column T formatting with StyleFlag Aspose.Cells | custom cell style creation Aspose.Cells .NET | apply border-only style Aspose.Cells | Excel column border customization Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new workbook, defines a style with a thin red left border, configures a StyleFlag to limit the application to border settings, applies the style to column T (index 19), adds a header cell for visual verification, and saves the file as ColumnT_RedLeftBorder.xlsx.
class Program
{
    static void Main()
    {
        // Initialize a new workbook
        Workbook workbook = new Workbook();

        // Access the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // Create a new style
        Style leftBorderStyle = workbook.CreateStyle();

        // Set the left border line style and color (red)
        leftBorderStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
        leftBorderStyle.Borders[BorderType.LeftBorder].Color = Color.Red;

        // Create a StyleFlag to indicate that only border settings should be applied
        StyleFlag flag = new StyleFlag
        {
            Borders = true
        };

        // Column T corresponds to index 19 (zero‑based)
        int columnIndex = 19;

        // Apply the style to the entire column
        worksheet.Cells.Columns[columnIndex].ApplyStyle(leftBorderStyle, flag);

        // Optionally, put a header in the first cell of column T to visualize the result
        worksheet.Cells[0, columnIndex].PutValue("Header with Red Left Border");

        // Save the workbook
        string outputPath = "ColumnT_RedLeftBorder.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);

        Console.WriteLine($"Workbook saved to '{outputPath}'. Red left border applied to column T.");
    }
}
