using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsThreeDExample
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

                // Add a rectangle shape to the worksheet
                // Parameters: drawing type, upper left row, upper left column,
                // upper left offset in pixels, upper left offset in pixels,
                // width in pixels, height in pixels
                Shape shape = worksheet.Shapes.AddShape(
                    MsoDrawingType.Rectangle,   // shape type
                    2,                         // upper left row
                    2,                         // upper left column
                    0,                         // upper left row offset (pixels)
                    0,                         // upper left column offset (pixels)
                    150,                       // width (pixels)
                    100);                      // height (pixels)

                // Access the 3D format of the shape
                ThreeDFormat threeD = shape.ThreeDFormat;

                // Set lighting direction to Top
                threeD.LightingDirection = LightRigDirectionType.Top;

                // Set a specular-like effect using LightAngle (Aspose.Cells does not expose SpecularPower directly)
                threeD.LightAngle = 80; // approximates specular power of 80

                // (Optional) Set other properties to make the effect visible
                threeD.Lighting = LightRigType.ThreePoint;   // choose a light rig
                threeD.Material = PresetMaterialType.Metal;  // give the shape a reflective material
                threeD.ExtrusionHeight = 30;                // give the shape some depth
                threeD.ContourWidth = 2;                    // outline width

                // Save the workbook to a file
                string outputPath = "ThreeDShape_TopLighting_Specular80.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}