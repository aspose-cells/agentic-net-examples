// Title: Add a WordArt shape, adjust its curvature, and save the workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add WordArt shape with custom curvature | set ShapeAdjustValues for WordArt geometry in Aspose.Cells | save Excel file after modifying WordArt adjustment guide with Aspose.Cells | change WordArt curvature programmatically in a .NET workbook | adjust first geometry guide of a WordArt shape using Aspose.Cells API
// Tags: Aspose.Cells add WordArt shape | WordArt curvature adjustment Aspose.Cells | ShapeAdjustValues property C# | Excel workbook save Aspose.Cells | geometry adjustment guide WordArt .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WordArtCurvatureDemo
{
    // The example creates a new Workbook, inserts a WordArt shape with a preset style, modifies the first geometry adjustment guide to achieve custom curvature, and saves the workbook as an Excel file, demonstrating error handling throughout.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add a WordArt shape
                //    Parameters: style, text, topRow, top (pixels), leftColumn, left (pixels), height (pixels), width (pixels)
                Shape wordArt = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,   // preset style
                    "Curved WordArt",                  // displayed text
                    2,    // top row index
                    20,   // vertical offset in pixels
                    2,    // left column index
                    20,   // horizontal offset in pixels
                    100,  // height in pixels
                    400   // width in pixels
                );

                // 3. Adjust the curvature of the WordArt
                //    The Geometry property provides access to the shape's adjustment guides.
                //    For most WordArt styles the first guide controls the curvature.
                Geometry geometry = wordArt.Geometry;

                if (geometry.ShapeAdjustValues.Count > 0)
                {
                    // Set the first adjustment value to 0.5 (range is typically 0.0 – 1.0)
                    geometry.ShapeAdjustValues[0].Value = 0.5;
                    Console.WriteLine("Adjusted first ShapeAdjustValue to 0.5 for custom curvature.");
                }
                else
                {
                    Console.WriteLine("No adjustment guides found on the WordArt shape.");
                }

                // 4. Save the workbook
                string outputPath = "WordArtCurved.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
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
