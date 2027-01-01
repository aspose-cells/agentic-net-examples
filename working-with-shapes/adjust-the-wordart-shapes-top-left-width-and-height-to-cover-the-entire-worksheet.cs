// Title: Resize a WordArt shape to fill the entire worksheet using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# resize WordArt shape to cover whole worksheet | How to set WordArt UpperLeftRow and LowerRightRow to fill sheet in Aspose.Cells | C# Aspose.Cells make WordArt move and size with cells | Determine used range for WordArt sizing with Aspose.Cells | Adjust WordArt pixel Height and Width based on worksheet rows Aspose.Cells
// Tags: adjust WordArt dimensions to match worksheet size Aspose.Cells | full-sheet WordArt placement C# | define shape bounds by cell indices Aspose.Cells | move and size placement option for Excel shapes Aspose.Cells | use worksheet used range for shape sizing Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WordArtFullSheetDemo
{
    // The example creates a workbook, adds a WordArt shape, calculates the worksheet's used range (or defaults to 50 rows × 20 columns), sets the shape's UpperLeftRow/Column to the first cell and LowerRightRow/Column to the last used cell, applies the MoveAndSize placement, optionally refines pixel Top, Left, Height, and Width based on estimated row height and column width, and saves the file as an Excel workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a WordArt shape with temporary size/position (will be adjusted later)
                // Parameters: style, text, topRow, top (pixel offset), leftColumn, left (pixel offset), height (pixel), width (pixel)
                Shape wordArt = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "Full Sheet WordArt",
                    0,      // topRow
                    0,      // top (pixel)
                    0,      // leftColumn
                    0,      // left (pixel)
                    100,    // height (pixel)
                    300);   // width (pixel)

                // Determine the used range of the worksheet
                // If the worksheet is empty, we still want to cover a reasonable default area (e.g., 50 rows x 20 columns)
                int totalRows = Math.Max(worksheet.Cells.MaxDisplayRange.RowCount, 50);
                int totalColumns = Math.Max(worksheet.Cells.MaxDisplayRange.ColumnCount, 20);

                // Set the shape to cover the entire worksheet area
                // Upper-left corner at cell (0,0)
                wordArt.UpperLeftRow = 0;
                wordArt.UpperLeftColumn = 0;

                // Lower-right corner at the last used cell
                wordArt.LowerRightRow = totalRows - 1;
                wordArt.LowerRightColumn = totalColumns - 1;

                // Ensure the shape moves and resizes with the cells
                wordArt.Placement = PlacementType.MoveAndSize;

                // Optionally adjust pixel based properties for finer control
                // Approximate default row height (15 points) and column width (64 pixels)
                int approxRowHeightPx = 15;
                int approxColumnWidthPx = 64;

                wordArt.Top = 0;
                wordArt.Left = 0;
                wordArt.Height = totalRows * approxRowHeightPx;
                wordArt.Width = totalColumns * approxColumnWidthPx;

                // Save the workbook
                string outputPath = "WordArtFullSheet.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"WordArt shape adjusted to cover the entire worksheet and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
