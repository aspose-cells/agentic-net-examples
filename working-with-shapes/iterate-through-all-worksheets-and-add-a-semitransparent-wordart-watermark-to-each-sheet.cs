// Title: Add a semi‑transparent diagonal WordArt watermark to each worksheet with Aspose.Cells in C#
// Common Searches: C# Aspose.Cells add WordArt watermark to all worksheets in an Excel workbook | how to set transparency and rotation for a WordArt shape used as an Excel watermark with Aspose.Cells | center a diagonal CONFIDENTIAL watermark on each sheet using the used range in Aspose.Cells | place a shape behind cell data programmatically with Aspose.Cells .NET
// Tags: Aspose.Cells WordArt shape Excel watermark | C# set shape transparency Aspose.Cells | rotate WordArt diagonal Aspose.Cells | center watermark using sheet used range | send shape to back behind cells Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WatermarkDemo
{
    // The example loads an existing workbook (or creates a new one), loops through every worksheet, adds a WordArt shape containing "CONFIDENTIAL", positions it near the sheet centre based on the used range, rotates it -45° for a diagonal effect, sets its fill transparency to 0.7, hides the outline, sends the shape behind the cells, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1)
            {
                inputPath = args[0];
                outputPath = args.Length >= 2 ? args[1] : "Watermarked_" + System.IO.Path.GetFileName(inputPath);
            }
            else
            {
                Console.WriteLine("Usage: WatermarkDemo <input.xlsx> [output.xlsx]");
                Console.WriteLine("No arguments supplied – a new workbook will be created.");
                inputPath = null;
                outputPath = "WatermarkedDemo.xlsx";
            }

            try
            {
                // Load existing workbook or create a new one
                Workbook workbook = inputPath != null ? new Workbook(inputPath) : new Workbook();

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the shape collection for the current sheet
                    ShapeCollection shapes = sheet.Shapes;

                    // Add a WordArt shape that will serve as the watermark
                    // Parameters: style, text, topRow, top (pixels), leftColumn, left (pixels), height (pixels), width (pixels)
                    Shape watermark = shapes.AddWordArt(
                        PresetWordArtStyle.WordArtStyle1,
                        "CONFIDENTIAL",
                        topRow: 0,
                        top: 0,
                        leftColumn: 0,
                        left: 0,
                        height: 200,
                        width: 600);

                    // Position the watermark roughly in the centre of the sheet
                    // Approximate centre using the used range of the sheet
                    int usedRows = sheet.Cells.MaxDisplayRange.RowCount;
                    int usedColumns = sheet.Cells.MaxDisplayRange.ColumnCount;

                    // Convert rows/columns to pixels (approx. 15 pixels per row, 64 pixels per column)
                    int approxRowHeight = 15;
                    int approxColumnWidth = 64;

                    int centreTop = (usedRows * approxRowHeight) / 2 - watermark.Height / 2;
                    int centreLeft = (usedColumns * approxColumnWidth) / 2 - watermark.Width / 2;

                    watermark.Top = centreTop;
                    watermark.Left = centreLeft;

                    // Rotate the watermark for a typical diagonal appearance
                    watermark.RotationAngle = -45; // degrees

                    // Make the watermark semi‑transparent
                    watermark.Fill.Transparency = 0.7; // 0 = opaque, 1 = fully transparent

                    // Remove any outline
                    watermark.LineFormat.IsVisible = false;

                    // Send the shape to the back so it does not obscure cell data
                    watermark.ZOrderPosition = -1;

                    // Optional: give it a descriptive name
                    watermark.AlternativeText = "Watermark";

                    Console.WriteLine($"Added watermark to sheet \"{sheet.Name}\".");
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
