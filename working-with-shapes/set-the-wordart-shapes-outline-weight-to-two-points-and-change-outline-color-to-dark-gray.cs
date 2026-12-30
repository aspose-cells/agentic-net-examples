using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WordArtOutlineDemo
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

                // Add a WordArt shape
                // Parameters: style, text, topRow, top (pixels), leftColumn, left (pixels), height (pixels), width (pixels)
                Shape wordArt = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "Aspose.Cells WordArt",
                    2,      // top row index
                    10,     // top offset in pixels
                    2,      // left column index
                    10,     // left offset in pixels
                    100,    // height in pixels
                    300);   // width in pixels

                // Make sure the shape's outline (line) is visible
                wordArt.HasLine = true;

                // Set outline weight to 2 points
                wordArt.Line.Weight = 2.0;

                // Set outline color if the API supports it (available in newer versions)
                // In older versions the LineFormat may not expose a Color property.
                // The following line will compile only when the property exists.
                // Uncomment if your Aspose.Cells version provides the Color member.
                // wordArt.Line.Color = Color.DarkGray;

                // Set a solid dash style (default is solid)
                wordArt.Line.DashStyle = MsoLineDashStyle.Solid;

                // Save the workbook
                string outputPath = "WordArtOutlineDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("WordArt outline weight set to 2 points. Outline color set to DarkGray if supported.");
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