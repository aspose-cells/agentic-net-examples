// Title: Insert a PNG image into cell K5 and automatically resize it to the cell dimensions using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells insert image into specific cell and fit it to cell size | how to place a picture in Excel cell K5 with Aspose.Cells .NET | resize picture to match Excel cell dimensions using Aspose.Cells API | set picture placement to MoveAndSize in Aspose.Cells C# example | retrieve column width in pixels Aspose.Cells for image scaling
// Tags: insert picture into worksheet cell Aspose.Cells | fit image to Excel cell dimensions .NET | picture placement MoveAndSize Aspose.Cells | get column width pixel Aspose.Cells | resize picture to cell size C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The sample creates a new Workbook, accesses the first Worksheet, adds a PNG image to cell K5, marks the picture as placed in the cell, obtains the cell's pixel width and height, resizes the picture to those dimensions, sets the placement to MoveAndSize so it moves and scales with the cell, and saves the workbook as output.xlsx.
class Program
{
    static void Main()
    {
        // Path to the image that will be inserted.
        string imagePath = "sample.png";

        // Verify that the image file exists.
        if (!File.Exists(imagePath))
        {
            Console.WriteLine($"Error: Image file not found at '{Path.GetFullPath(imagePath)}'.");
            return;
        }

        try
        {
            // Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Target cell: K5 (zero‑based indices: row 4, column 10)
            int targetRow = 4;      // Row 5
            int targetColumn = 10;  // Column K

            // Add the picture to the worksheet.
            int pictureIndex = sheet.Pictures.Add(targetRow, targetColumn, imagePath);
            Picture picture = sheet.Pictures[pictureIndex];

            // Place the picture inside the cell.
            picture.IsPlacedInCell = true;

            // Retrieve the pixel dimensions of the target cell.
            double cellWidth = sheet.Cells.GetColumnWidthPixel(targetColumn);
            double cellHeight = sheet.Cells.GetRowHeightPixel(targetRow);

            // Resize the picture to match the cell dimensions (cast to int).
            picture.Width = (int)cellWidth;
            picture.Height = (int)cellHeight;

            // Ensure the picture moves and resizes with the cell.
            picture.Placement = PlacementType.MoveAndSize;

            // Save the workbook.
            string outputPath = "output.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
