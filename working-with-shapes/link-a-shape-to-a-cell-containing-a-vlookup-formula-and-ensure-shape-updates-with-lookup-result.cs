using System;
using System.Drawing;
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

            // Populate a lookup table (A1:B5)
            sheet.Cells["A1"].PutValue("Key");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["A4"].PutValue("Cherry");
            sheet.Cells["B4"].PutValue(30);
            sheet.Cells["A5"].PutValue("Date");
            sheet.Cells["B5"].PutValue(40);

            // Cell C2 contains a VLOOKUP formula that looks up "Banana"
            sheet.Cells["C2"].Formula = "=VLOOKUP(\"Banana\",A2:B5,2,FALSE)";

            // Add a rectangle shape to the worksheet
            Shape shape = sheet.Shapes.AddShape(
                MsoDrawingType.Rectangle, // shape type
                5,   // upper left row
                0,   // upper left column
                5,   // top offset in pixels
                0,   // left offset in pixels
                120, // width in pixels
                30   // height in pixels
            );

            // Link the shape's displayed text to the result of the VLOOKUP in C2
            shape.Text = "=C2"; // Formula that references the target cell

            // Optional: format the shape for better visibility
            // Note: FillColor property may not be available in some versions; omitted for compatibility
            shape.Line.Weight = 1.0;
            shape.Line.DashStyle = MsoLineDashStyle.Solid;

            // Define output file path
            string outputPath = "LinkedShape.xlsx";

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}