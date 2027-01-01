// Title: How to batch insert the same SVG logo into the top‑right corner of every worksheet using Aspose.Cells for .NET
// Common Searches: C# code to add an SVG logo to all worksheets in an Excel file with Aspose.Cells | Aspose.Cells place image in top right cell of each sheet programmatically | Batch insert picture into every worksheet of a workbook using Aspose.Cells .NET | Add company logo SVG to each sheet's header area with Aspose.Cells | Automate inserting SVG image at the first row, last column plus offset in Excel using Aspose.Cells
// Tags: batch insert svg picture Aspose.Cells | add logo to top‑right corner worksheet | pictures.Add method with svg file | iterate worksheets insert image C# | set picture size freefloating Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace InsertSvgLogoBatch
{
    // The example validates three command‑line arguments, loads the specified workbook, iterates through all worksheets, calculates a column two positions right of the last used column, and inserts the SVG logo using Pictures.Add. It then sets the picture width and height to 120 px, makes the placement free‑floating, and saves the updated workbook to the provided output path.
    class Program
    {
        /// <param name="args">
        /// args[0] – Path to the source workbook (e.g., "input.xlsx").
        /// args[1] – Path to the SVG logo file (e.g., "logo.svg").
        /// args[2] – Path where the modified workbook will be saved (e.g., "output.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: InsertSvgLogoBatch <workbookPath> <svgLogoPath> <outputPath>");
                return;
            }

            string workbookPath = args[0];
            string svgLogoPath = args[1];
            string outputPath = args[2];

            // Verify that the input files exist
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found – {workbookPath}");
                return;
            }

            if (!File.Exists(svgLogoPath))
            {
                Console.WriteLine($"Error: SVG logo file not found – {svgLogoPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Determine the column index for the top‑right corner.
                    // Use the last used column + 2 to leave a small gap.
                    int lastUsedColumn = sheet.Cells.MaxColumn;
                    int targetColumn = lastUsedColumn + 2; // two columns to the right of the last used cell
                    int targetRow = 0; // first row (zero‑based)

                    // Add the SVG picture.
                    // The overload that accepts a file path automatically detects the image type,
                    // and SVG is supported.
                    int pictureIndex = sheet.Pictures.Add(targetRow, targetColumn, svgLogoPath);
                    Picture picture = sheet.Pictures[pictureIndex];

                    // Optional: adjust size (pixels) and placement.
                    picture.Width = 120;   // desired width in pixels
                    picture.Height = 120;  // desired height in pixels
                    picture.Placement = PlacementType.FreeFloating;

                    Console.WriteLine($"Inserted SVG into sheet \"{sheet.Name}\" at row {targetRow}, column {targetColumn}.");
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
