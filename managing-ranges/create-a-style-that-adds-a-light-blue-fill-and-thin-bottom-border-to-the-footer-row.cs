// Title: How to format a footer row with a light‑blue fill and thin bottom border using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add light blue background to a specific row | Set thin bottom border on a footer row with Aspose.Cells .NET | Apply StyleFlag for cell shading and bottom border in an Excel workbook using Aspose.Cells | Create a styled footer row with solid fill and border in C# Aspose.Cells example | How to style the last row of a worksheet with background color and border in Aspose.Cells
// Tags: StyleFlag cell shading Aspose.Cells C# | solid light blue fill Aspose.Cells | thin bottom border Aspose.Cells | footer row styling Aspose.Cells .NET | apply style to row Aspose.Cells C#

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a workbook, adds header, data, and a footer row, defines a style with a LightBlue solid fill and a thin black bottom border, uses a StyleFlag to apply shading and border settings, applies the style to each cell in the footer row, auto‑fits columns, and saves the file as FooterStyle.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Initialize a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate some sample data (5 rows of data + 1 footer row)
            int dataRows = 5;
            int columns = 3; // A, B, C

            // Header
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Quantity");
            cells["C1"].PutValue("Price");

            // Data rows
            for (int i = 0; i < dataRows; i++)
            {
                int row = i + 1; // start from row 2 (index 1)
                cells[row, 0].PutValue($"Item {i + 1}");
                cells[row, 1].PutValue(10 + i * 5);
                cells[row, 2].PutValue(2.5 + i);
            }

            // Footer row index (after data rows)
            int footerRow = dataRows + 1; // zero‑based index

            // Create a style for the footer
            Style footerStyle = workbook.CreateStyle();

            // Light blue fill
            footerStyle.ForegroundColor = Color.LightBlue;
            footerStyle.Pattern = BackgroundType.Solid;

            // Thin bottom border (black)
            footerStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
            footerStyle.Borders[BorderType.BottomBorder].Color = Color.Black;

            // Define which parts of the style should be applied
            StyleFlag flag = new StyleFlag
            {
                CellShading = true,   // apply fill
                Borders = true,       // apply border settings
                BottomBorder = true   // specifically enable bottom border
            };

            // Apply the style to each cell in the footer row
            for (int col = 0; col < columns; col++)
            {
                cells[footerRow, col].PutValue("Footer");
                cells[footerRow, col].SetStyle(footerStyle, flag);
            }

            // Auto‑fit columns for better appearance
            sheet.AutoFitColumns();

            // Save the workbook
            string outputPath = "FooterStyle.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
