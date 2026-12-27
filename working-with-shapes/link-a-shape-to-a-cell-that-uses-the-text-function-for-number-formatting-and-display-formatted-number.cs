using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Put a raw number in cell A1
            sheet.Cells["A1"].PutValue(1234.567);

            // Use TEXT function in cell B1 for number formatting
            sheet.Cells["B1"].Formula = "=TEXT(A1,\"$#,##0.00\")";

            // Add a rectangle shape to the worksheet
            // Parameters: shape type, upper left row, upper left row offset,
            // upper left column, upper left column offset, height, width
            Shape shape = sheet.Shapes.AddShape(
                MsoDrawingType.Rectangle,
                5, 0,   // upper left row and offset
                5, 0,   // upper left column and offset
                100,    // height (in points)
                200);   // width (in points)

            // Link the shape's text to cell B1 (which contains the formatted number)
            shape.Text = "=B1";

            // Define output file path
            string outputPath = "LinkedShape.xlsx";

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}