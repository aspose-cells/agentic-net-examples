// Title: How to apply a diagonal crosshatch fill pattern with custom colors to placeholder cells using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells set diagonal crosshatch pattern on specific cells | apply custom foreground and background colors to cell style in Aspose.Cells | populate placeholder text and add patterned fill in Excel with Aspose.Cells .NET | create diagonal crosshatch background for cells A1 B2 C3 D4 using Aspose.Cells | Aspose.Cells style pattern DiagonalCrosshatch example C#
// Tags: Aspose.Cells patterned cell background | cell style color customization Aspose.Cells | Excel cell fill pattern C# Aspose.Cells | placeholder cell formatting Aspose.Cells | BackgroundType.DiagonalCrosshatch usage

using System;
using System.Drawing;
using Aspose.Cells;

namespace ApplyDiagonalCrosshatchFill
{
    // The example creates a new workbook, writes the word "Placeholder" into cells A1, B2, C3, and D4, applies a style with a DiagonalCrosshatch pattern (blue lines on a yellow background), and saves the file as DiagonalCrosshatchPlaceholder.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Define cells that contain placeholder text.
                string[] placeholderCells = { "A1", "B2", "C3", "D4" };

                // Populate placeholder text and apply the diagonal crosshatch fill.
                foreach (string cellName in placeholderCells)
                {
                    // Put placeholder text into the cell.
                    Cell cell = worksheet.Cells[cellName];
                    cell.PutValue("Placeholder");

                    // Create a new style for the cell.
                    Style style = workbook.CreateStyle();

                    // Set the fill pattern to DiagonalCrosshatch.
                    style.Pattern = BackgroundType.DiagonalCrosshatch;

                    // Define foreground and background colors for the pattern.
                    // ForegroundColor is the color of the pattern lines.
                    // BackgroundColor is the base fill color.
                    style.ForegroundColor = Color.FromArgb(255, 0, 0, 255); // Blue pattern lines
                    style.BackgroundColor = Color.FromArgb(255, 255, 255, 0); // Yellow background

                    // Apply the style to the cell.
                    cell.SetStyle(style);
                }

                // Save the workbook to a file.
                string outputPath = "DiagonalCrosshatchPlaceholder.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.Error.WriteLine("An error occurred while applying the diagonal crosshatch fill:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
