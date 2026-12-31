using System;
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

            // Add a WordArt shape.
            // Parameters: style, text, topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
            Shape wordArt = worksheet.Shapes.AddWordArt(
                PresetWordArtStyle.WordArtStyle1, // preset style
                "Diagonal WordArt",               // text
                0,    // topRow (first row)
                0,    // top pixel offset
                0,    // leftColumn (first column)
                0,    // left pixel offset
                200,  // height in pixels
                800   // width in pixels
            );

            // Set rotation to 45 degrees
            // The RotationAngle property expects a float value representing degrees.
            wordArt.RotationAngle = 45f;

            // Optionally, adjust the shape's placement so it stays where we positioned it
            wordArt.Placement = PlacementType.FreeFloating;

            // Save the workbook
            string outputPath = "WordArtDiagonal.xlsx";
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