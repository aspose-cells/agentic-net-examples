using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Path to the image that will be inserted.
        // Replace this with a valid image file path on your machine.
        const string imagePath = "example.jpg";

        if (!File.Exists(imagePath))
        {
            Console.WriteLine($"Error: Image file \"{imagePath}\" not found.");
            return;
        }

        // Create a new workbook and get the first worksheet.
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // C9 corresponds to row index 8 (zero‑based) and column index 2 (zero‑based).
        const int targetRow = 8;      // Row 9
        const int targetColumn = 2;   // Column C

        // Add the picture anchored to cell C9.
        // The Add method returns the index of the picture in the collection.
        int pictureIndex = sheet.Pictures.Add(targetRow, targetColumn, imagePath);
        Picture picture = sheet.Pictures[pictureIndex];

        // Ensure the picture is linked to the cell (FreeFloating allows exact positioning).
        picture.Placement = PlacementType.FreeFloating;

        // Retrieve the absolute X (Left) and Y (Top) coordinates.
        // The Shape base class provides Left and Top properties in points.
        double absoluteX = picture.Left; // distance from the left edge of the worksheet
        double absoluteY = picture.Top;  // distance from the top edge of the worksheet

        Console.WriteLine($"Picture added at cell C9 (row {targetRow + 1}, column {targetColumn + 1}).");
        Console.WriteLine($"Absolute X (Left) coordinate: {absoluteX} points");
        Console.WriteLine($"Absolute Y (Top) coordinate: {absoluteY} points");

        // Optionally, save the workbook to verify the picture placement.
        const string outputPath = "PictureLinkedToC9.xlsx";
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}