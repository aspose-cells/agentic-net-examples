// Title: Add a rectangle auto‑shape with a clickable hyperlink to an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: how to add a rectangle shape with a hyperlink in Aspose.Cells C# | Aspose.Cells C# create an auto shape that links to an external website | set hyperlink on an Excel shape using Aspose.Cells .NET API | C# code to insert a shape with a URL in an Excel file with Aspose.Cells | add clickable rectangle shape to worksheet with Aspose.Cells for .NET
// Tags: add rectangle auto shape Aspose.Cells | set shape hyperlink address .NET | customize shape fill and line Aspose.Cells | save workbook with shape hyperlink C# | Aspose.Cells shape hyperlink example

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace ShapeHyperlinkDemo
{
    // The sample creates a new workbook, inserts a rectangle auto‑shape on the first worksheet, styles its fill and border, assigns a hyperlink to https://www.aspose.com with a screen tip, and saves the file as ShapeWithHyperlink.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DemoSheet";

                // Define shape position and size (row, column, top, left, height, width)
                int upperLeftRow = 2;      // 0‑based row index
                int upperLeftColumn = 2;   // 0‑based column index
                int top = 0;
                int left = 0;
                int height = 100;          // shape height in points
                int width = 200;           // shape width in points

                // Add a rectangle auto‑shape to the worksheet
                Shape shape = worksheet.Shapes.AddAutoShape(
                    AutoShapeType.Rectangle,
                    upperLeftRow,
                    upperLeftColumn,
                    top,
                    left,
                    height,
                    width);

                // Set visual properties
                shape.Text = "Visit Aspose";
                shape.Fill.SolidFill.Color = Color.LightBlue;
                shape.Line.Weight = 1.5;
                shape.Line.DashStyle = MsoLineDashStyle.Solid;

                // Configure the shape's hyperlink (read‑only property, but its members are settable)
                Hyperlink hyperlink = shape.Hyperlink;
                hyperlink.Address = "https://www.aspose.com";
                hyperlink.ScreenTip = "Open Aspose website";

                // Save the workbook
                string outputPath = "ShapeWithHyperlink.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The shape contains a clickable hyperlink to https://www.aspose.com");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
