// Title: Create a rectangle shape linked to a cell with a TEXT percentage formula and verify it using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set rectangle shape text to =TEXT(B2,"0%") | How to link a shape to a worksheet cell using a TEXT formula in Aspose.Cells | Calculate shape formulas after adding a rectangle in an Aspose.Cells workbook | Display cell value as percentage inside a shape with Aspose.Cells .NET | Verify shape text after workbook calculation in Aspose.Cells C# example
// Tags: add rectangle shape Aspose.Cells | shape text linked via TEXT formula | custom percentage format shape text Aspose.Cells | evaluate shape formulas Aspose.Cells .NET | save workbook with linked shape C#

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkAndTextDemo
{
    // The sample creates a new workbook, writes a decimal to cell B2, adds a rectangle shape, assigns the shape's text to the formula =TEXT(B2,"0%"), runs formula calculation so the shape displays the formatted percentage, prints the resulting text for verification, and saves the file as ShapeLinkedWithText.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Put a decimal value into cell B2.
                sheet.Cells["B2"].PutValue(0.256);

                // 3. Add a rectangle shape.
                // Parameters: upper‑left row, upper‑left row offset (pixels),
                //             upper‑left column, upper‑left column offset (pixels),
                //             height (pixels), width (pixels)
                Shape shape = sheet.Shapes.AddRectangle(2, 0, 2, 0, 60, 150);

                // Give the shape a visible border.
                shape.Line.Weight = 1.0; // line thickness in points

                // 4. Set the shape's text to a formula that uses TEXT() with a custom percentage format.
                shape.Text = "=TEXT(B2,\"0%\")";

                // 5. Calculate all formulas so the shape's text is updated.
                workbook.CalculateFormula();

                // 6. Verify the result.
                Console.WriteLine("Shape text after calculation: " + shape.Text);

                // 7. Save the workbook.
                string outFile = "ShapeLinkedWithText.xlsx";

                // Ensure the output directory exists.
                string outDir = Path.GetDirectoryName(Path.GetFullPath(outFile));
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }

                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
