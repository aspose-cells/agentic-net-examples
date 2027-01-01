using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace GroupWordArtExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add three WordArt shapes with different positions
                Shape wordArt1 = sheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "First",
                    2,   // top row index
                    10,  // top offset (pixels)
                    2,   // left column index
                    10,  // left offset (pixels)
                    60,  // height (pixels)
                    200  // width (pixels)
                );

                Shape wordArt2 = sheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle2,
                    "Second",
                    5,
                    10,
                    5,
                    10,
                    60,
                    200
                );

                Shape wordArt3 = sheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle3,
                    "Third",
                    8,
                    10,
                    8,
                    10,
                    60,
                    200
                );

                // Group the three WordArt shapes
                Shape[] shapesToGroup = new Shape[] { wordArt1, wordArt2, wordArt3 };
                Shape groupShape = sheet.Shapes.Group(shapesToGroup);

                // Verify that the created shape is a group
                if (groupShape.IsGroup)
                {
                    Console.WriteLine("WordArt shapes successfully grouped.");
                }
                else
                {
                    Console.WriteLine("Grouping failed; the returned shape is not a group.");
                }

                // Lock the group to prevent editing/moving (use IsLocked property)
                groupShape.IsLocked = true;
                Console.WriteLine("Group shape locked.");

                // Save the workbook as XLSX
                string outputPath = "GroupedWordArt.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}