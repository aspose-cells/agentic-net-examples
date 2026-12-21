// Title: Create and anchor a WordArt shape to a cell range with MoveAndSize placement using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add WordArt to a specific cell range and anchor it | How to set a WordArt shape to move and resize with cells in Aspose.Cells .NET | C# example of shape placement MoveAndSize in Aspose.Cells | Anchor WordArt between B3 and E5 using Aspose.Cells API | Set UpperLeftRow, UpperLeftColumn, LowerRightRow, LowerRightColumn for WordArt in Aspose.Cells
// Tags: add WordArt shape Aspose.Cells | anchor shape to cell range Aspose.Cells | shape placement MoveAndSize .NET | set UpperLeftRow UpperLeftColumn Aspose.Cells | WordArt positioning Excel worksheet C#

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WordArtAnchorExample
{
    // The sample creates a new workbook, defines the cell range B3:E5, adds a WordArt shape with a preset style, anchors it by setting UpperLeftRow/Column and LowerRightRow/Column, configures the shape's Placement to MoveAndSize so it moves and resizes with the cells, and saves the file as WordArtAnchored.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting Excel file will be saved.
            // Adjust the path as needed for your environment.
            string outputPath = "WordArtAnchored.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the cell range that will anchor the WordArt.
                // Example: B3 (row 2, column 1) to E5 (row 4, column 4)
                int startRow = 2;      // Zero‑based index (row 3 in Excel)
                int startColumn = 1;   // Zero‑based index (column B)
                int endRow = 4;        // Row 5 in Excel
                int endColumn = 4;     // Column E

                // Add a WordArt shape.
                // Parameters: style, text, topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
                Shape wordArt = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "Aspose.Cells WordArt",
                    startRow,          // Upper left row
                    0,                 // Top offset in pixels
                    startColumn,       // Upper left column
                    0,                 // Left offset in pixels
                    60,                // Height in pixels
                    300);              // Width in pixels

                // Anchor the shape to the defined cell range.
                wordArt.UpperLeftRow = startRow;
                wordArt.UpperLeftColumn = startColumn;
                wordArt.LowerRightRow = endRow;
                wordArt.LowerRightColumn = endColumn;

                // Set the placement so the shape moves and resizes with the cells.
                wordArt.Placement = PlacementType.MoveAndSize;

                // Optional: output some diagnostics.
                Console.WriteLine("WordArt added. IsWordArt: " + wordArt.IsWordArt);
                Console.WriteLine($"Anchored from ({startRow},{startColumn}) to ({endRow},{endColumn})");
                Console.WriteLine("Placement set to: " + wordArt.Placement);

                // Save the workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the WordArt shape:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
