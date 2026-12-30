using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

class Program
{
    static void Main()
    {
        // Path to the output Excel file
        const string outputPath = "UngroupWordArtDemo.xlsx";

        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // 2. Add two WordArt shapes to the worksheet
            //    Parameters: style, text, topRow, top, leftColumn, left, height, width
            Shape wordArt1 = worksheet.Shapes.AddWordArt(
                PresetWordArtStyle.WordArtStyle1,
                "First WordArt",
                2,   // topRow
                10,  // top (pixels)
                2,   // leftColumn
                10,  // left (pixels)
                100, // height (pixels)
                300  // width (pixels)
            );

            Shape wordArt2 = worksheet.Shapes.AddWordArt(
                PresetWordArtStyle.WordArtStyle2,
                "Second WordArt",
                6,   // topRow
                10,  // top (pixels)
                6,   // leftColumn
                10,  // left (pixels)
                100, // height (pixels)
                300  // width (pixels)
            );

            // 3. Group the two WordArt shapes
            Shape[] shapesToGroup = new Shape[] { wordArt1, wordArt2 };
            Shape groupShape = worksheet.Shapes.Group(shapesToGroup);

            // Verify that the created shape is a group
            if (!groupShape.IsGroup)
            {
                Console.WriteLine("Grouping failed – the returned shape is not a group.");
                return;
            }

            // Cast to GroupShape to access Ungroup method
            GroupShape group = groupShape as GroupShape;
            if (group == null)
            {
                Console.WriteLine("Casting to GroupShape failed.");
                return;
            }

            // 4. Ungroup the previously grouped WordArt shapes
            // Ungroup returns void; after this call the original shapes are back in the worksheet
            group.Ungroup();

            // 5. Modify each shape independently
            Shape[] individualShapes = new Shape[] { wordArt1, wordArt2 };
            for (int i = 0; i < individualShapes.Length; i++)
            {
                Shape s = individualShapes[i];

                // Ensure we are dealing with a WordArt shape
                if (s.IsWordArt)
                {
                    // Example modifications:
                    // - Change fill color
                    // - Rotate each shape differently
                    // - Adjust the text
                    s.Fill.SolidFill.Color = (i == 0) ? Color.LightBlue : Color.LightGreen;
                    s.RotationAngle = (i == 0) ? 0 : 15; // second shape rotated 15 degrees
                    s.Text = $"Modified WordArt {i + 1}";
                }
            }

            // 6. Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}