using System;
using System.Drawing;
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
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a rectangle shape to the worksheet
            // Parameters: type, upper left row, upper left column, top offset, left offset, height, width
            Shape shape = worksheet.Shapes.AddShape(
                MsoDrawingType.Rectangle, // shape type
                2,   // upper left row
                2,   // upper left column
                10,  // top offset (points)
                10,  // left offset (points)
                150, // height (points)
                200  // width (points)
            );

            shape.Text = "3D Shape";

            // Access the ThreeDFormat object of the shape
            ThreeDFormat threeD = shape.ThreeDFormat;

            // ---------- Bevel settings ----------
            // Top bevel
            threeD.TopBevelType = BevelType.SoftRound;
            threeD.TopBevelWidth = 12;   // points
            threeD.TopBevelHeight = 12;  // points

            // Bottom bevel
            threeD.BottomBevelType = BevelType.Divot;
            threeD.BottomBevelWidth = 8;   // points
            threeD.BottomBevelHeight = 8;  // points

            // ---------- Extrusion ----------
            threeD.ExtrusionHeight = 30; // points

            // ---------- Rotation ----------
            threeD.RotationX = 30; // degrees around X‑axis
            threeD.RotationY = 20; // degrees around Y‑axis
            threeD.RotationZ = 15; // degrees around Z‑axis

            // ---------- Material & Lighting ----------
            threeD.Material = PresetMaterialType.Metal;
            threeD.Lighting = LightRigType.ThreePoint;
            threeD.LightingDirection = LightRigDirectionType.Top;
            threeD.LightAngle = 45; // degrees

            // ---------- Contour ----------
            // Retrieve the existing contour color object, modify it, and assign back
            CellsColor contour = threeD.ContourColor;
            contour.Color = Color.DarkGray;
            contour.Transparency = 0; // fully opaque
            threeD.ContourColor = contour;
            threeD.ContourWidth = 2; // points

            // Save the workbook
            string outputPath = "ThreeDShapeDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}