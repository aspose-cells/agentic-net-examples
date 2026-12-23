// Title: Create a rectangle shape, set its text to a currency‑formatted cell value, and link the shape to the cell using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add a rectangle shape and set its text from a cell's formatted value | How to create an internal hyperlink from a shape to a specific cell in Excel using Aspose.Cells | Retrieve a currency formatted display string from a cell and assign it to a shape in .NET | Link a shape to cell A1 with currency format using Aspose.Cells for .NET | Set shape text to a cell's display string and hyperlink it in an Excel workbook with Aspose.Cells
// Tags: insert rectangle shape Aspose.Cells .NET | assign shape text from cell display string | apply built‑in currency number format Aspose.Cells | create internal hyperlink for shape in Excel | link shape to worksheet cell Aspose.Cells | retrieve formatted cell value C# Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a new workbook, writes a numeric value to cell A1, applies the built‑in currency format, extracts the formatted display string, inserts a rectangle shape, sets the shape's text to that string, adds an internal hyperlink from the shape to cell A1, prints verification details, and saves the workbook as ShapeLinkDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // 2. Put a numeric value into cell A1
            Cell targetCell = sheet.Cells["A1"];
            targetCell.PutValue(1234.56);

            // 3. Apply a currency number format (built‑in format #5 = "$#,##0_);($#,##0)")
            Style cellStyle = targetCell.GetStyle();
            cellStyle.Number = 5; // Currency format
            targetCell.SetStyle(cellStyle);

            // 4. Retrieve the formatted text using the cell's display string
            string formattedText = targetCell.DisplayStringValue; // e.g. "$1,234.56"

            // 5. Add a rectangle shape to the worksheet
            // Parameters: shape type, upper left row, upper left column, row offset (px), column offset (px), height (px), width (px)
            Shape shape = sheet.Shapes.AddShape(MsoDrawingType.Rectangle, 2, 1, 0, 0, 100, 200);

            // 6. Set the shape's text to the formatted cell value
            shape.Text = formattedText;

            // 7. Link the shape to cell A1 (internal hyperlink)
            // Use the Address property for an internal cell reference
            shape.Hyperlink.Address = "Sheet1!A1";

            // 8. Verify: output shape text and hyperlink details to console
            Console.WriteLine("Shape Text: " + shape.Text);
            Console.WriteLine("Shape Hyperlink Address: " + shape.Hyperlink.Address);

            // 9. Save the workbook to a file
            string outputPath = "ShapeLinkDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine("Workbook saved to: " + outputPath);
        }
        catch (Exception ex)
        {
            // Any unexpected error will be printed to the console
            Console.WriteLine("Error: " + ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
