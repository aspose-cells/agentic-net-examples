// Title: How to duplicate a WordArt shape, move it to a different cell range, and change its text with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# duplicate WordArt shape to another cell | Change text of a copied WordArt shape using Aspose.Cells .NET | AddCopy method example for moving shapes between rows and columns in Aspose.Cells | Copy WordArt to a specific row and column in an Excel workbook with Aspose.Cells | Programmatically relocate and edit WordArt in C# using Aspose.Cells
// Tags: AddCopy shape duplication API Aspose.Cells | relocate copied shape to target cell range C# | modify WordArt text property Aspose.Cells | preset WordArt style usage Aspose.Cells | copy WordArt between worksheet cells .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WordArtDuplicateDemo
{
    // The example creates a workbook, adds a WordArt shape, duplicates it to a different row and column using the AddCopy overload, updates the copied shape's Text property, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add an original WordArt shape.
                // Parameters: style, text, upperLeftRow, topOffset, upperLeftColumn,
                // leftOffset, height (pixels), width (pixels)
                Shape originalWordArt = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle2, // preset style
                    "Original WordArt",               // initial text
                    2,    // upper left row index (0‑based)
                    0,    // vertical offset in pixels
                    2,    // upper left column index (0‑based)
                    0,    // horizontal offset in pixels
                    100,  // height in pixels
                    400   // width in pixels
                );

                Console.WriteLine("Original WordArt added at row 2, column 2.");

                // 3. Duplicate the WordArt shape.
                // Use the overload that requires row, top offset, column, left offset.
                int targetRow = 10;      // row where the copy will be placed
                int targetColumn = 5;    // column where the copy will be placed

                Shape copiedWordArt = worksheet.Shapes.AddCopy(
                    originalWordArt,
                    targetRow,   // top row index
                    0,           // top offset in pixels
                    targetColumn,// left column index
                    0            // left offset in pixels
                );

                Console.WriteLine($"WordArt duplicated to row {targetRow}, column {targetColumn}.");

                // 4. Change the text of the copied shape.
                copiedWordArt.Text = "Copied and Modified WordArt";

                Console.WriteLine("Text of the copied WordArt has been updated.");

                // 5. Save the workbook to a file.
                string outputPath = "WordArtDuplicateDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
