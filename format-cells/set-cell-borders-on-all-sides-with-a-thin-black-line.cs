// Title: Add thin black borders to every side of a cell using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set thin black border on a single cell | How to apply borders to all sides of an Excel cell with Aspose.Cells | C# code to style cell with thin black borders using Aspose.Cells | Apply uniform border style to a cell in Aspose.Cells .NET | Set top, bottom, left, right borders thin black Aspose.Cells example
// Tags: set cell borders Aspose.Cells C# | thin black border style Aspose.Cells | uniform cell border formatting Aspose.Cells | cell style formatting Excel workbook C# | customize cell border color Aspose.Cells | apply border to single cell Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a workbook, writes text to cell A1, defines a style with thin black borders on all four edges, applies the style to the cell, and saves the file as CellBordersDemo.xlsx using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Target cell (you can change the address as needed)
            Cell cell = cells["A1"];
            cell.PutValue("Cell with thin black borders");

            // Create a style object
            Style style = workbook.CreateStyle();

            // Set thin black line style for all four borders
            style.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
            style.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
            style.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
            style.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

            // Set border color to black
            style.Borders[BorderType.TopBorder].Color = Color.Black;
            style.Borders[BorderType.BottomBorder].Color = Color.Black;
            style.Borders[BorderType.LeftBorder].Color = Color.Black;
            style.Borders[BorderType.RightBorder].Color = Color.Black;

            // Apply the style to the cell
            cell.SetStyle(style);

            // Save the workbook
            string outputFile = "CellBordersDemo.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
