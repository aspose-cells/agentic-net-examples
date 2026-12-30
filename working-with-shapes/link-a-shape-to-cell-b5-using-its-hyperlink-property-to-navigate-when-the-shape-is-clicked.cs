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
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Sheet1";

            // Put a value in the target cell B5 so we can see the navigation result
            sheet.Cells["B5"].PutValue("Target Cell B5");

            // Add a rectangle shape that will act as a clickable hyperlink
            // Parameters: drawing type, top row, top offset (pixels), left column, left offset (pixels), height (pixels), width (pixels)
            Shape shape = sheet.Shapes.AddShape(
                MsoDrawingType.Rectangle,
                1,          // top row (zero‑based)
                5,          // top offset in pixels
                1,          // left column (zero‑based)
                5,          // left offset in pixels
                50,         // height in pixels
                100);       // width in pixels

            shape.Name = "LinkToB5";
            shape.AlternativeText = "Click to navigate to B5";

            // Configure the shape's hyperlink to point to cell B5 on the same sheet
            // For an internal link, set the Address to the cell reference (including sheet name)
            shape.Hyperlink.Address = $"'{sheet.Name}'!B5";
            shape.Hyperlink.ScreenTip = "Jump to B5";

            // Determine output path and ensure the directory exists
            string outputPath = "ShapeLinkDemo.xlsx";
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'. Open it in Excel and click the shape to jump to B5.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}