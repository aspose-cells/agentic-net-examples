using System;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace WordArtLinqDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Get the ShapeCollection of the worksheet
                ShapeCollection shapes = worksheet.Shapes;

                // Add a few shapes: two WordArt and two regular shapes
                // WordArt shape 1
                Shape wordArt1 = shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle2, // style
                    "Hello World!",                  // text
                    2, 0,                            // topRow, top (pixels)
                    2, 0,                            // leftColumn, left (pixels)
                    100, 400);                       // height, width (pixels)

                // WordArt shape 2
                Shape wordArt2 = shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle7,
                    "Aspose.Cells",
                    6, 0,
                    2, 0,
                    100, 400);

                // Regular rectangle shape
                shapes.AddRectangle(10, 0, 10, 0, 80, 150);

                // Regular textbox shape
                TextBox txtBox = shapes.AddTextBox(12, 0, 12, 0, 80, 200);
                txtBox.Text = "Regular TextBox";

                // Use LINQ to filter only WordArt shapes
                var wordArtShapes = shapes
                    .Cast<Shape>()
                    .Where(s => s.IsWordArt);

                // Apply batch style changes to each WordArt shape
                foreach (Shape wa in wordArtShapes)
                {
                    try
                    {
                        // Change font properties via TextEffect
                        wa.TextEffect.FontName = "Calibri";
                        wa.TextEffect.FontSize = 24;          // 24 points
                        wa.TextEffect.FontBold = true;
                        wa.TextEffect.FontItalic = false;

                        // Set fill type to solid (color defaults to automatic)
                        wa.Fill.FillType = FillType.Solid;

                        Console.WriteLine($"Applied style to WordArt shape with text: \"{wa.Text}\"");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error styling WordArt shape \"{wa.Text}\": {ex.Message}");
                    }
                }

                // Save the workbook to a file
                string outputPath = Path.Combine(Environment.CurrentDirectory, "WordArtStyleDemo.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}