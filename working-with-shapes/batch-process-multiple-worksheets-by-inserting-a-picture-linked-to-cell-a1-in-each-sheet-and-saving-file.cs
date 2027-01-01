using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace BatchInsertPicture
{
    class Program
    {
        /// <summary>
        /// Inserts a picture anchored to cell A1 in every worksheet of the workbook.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the source Excel file (e.g., input.xlsx)
        /// args[1] - Path to the image file to insert (e.g., picture.png)
        /// args[2] - Path for the output Excel file (e.g., output.xlsx)
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: BatchInsertPicture <inputWorkbook> <imageFile> <outputWorkbook>");
                return;
            }

            string workbookPath = args[0];
            string imagePath = args[1];
            string outputPath = args[2];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at '{imagePath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Read the image once into a byte array to avoid opening the file repeatedly
                byte[] imageBytes = File.ReadAllBytes(imagePath);

                // Process each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the shape collection for the current worksheet
                    ShapeCollection shapes = sheet.Shapes;

                    // Anchor the picture to cell A1 (row 0, column 0)
                    // Using the overload that takes topRow, leftColumn, bottomRow, rightColumn, Stream
                    // Setting bottomRow and rightColumn to the same cell keeps the picture anchored to that cell.
                    using (MemoryStream ms = new MemoryStream(imageBytes))
                    {
                        // AddPicture returns a Picture object which can be further customized if needed
                        Picture pic = shapes.AddPicture(
                            topRow: 0,          // Row index of upper‑left corner (A1 => row 0)
                            leftColumn: 0,      // Column index of upper‑left corner (A1 => column 0)
                            bottomRow: 0,       // Row index of lower‑right corner (same cell to anchor)
                            rightColumn: 0,     // Column index of lower‑right corner
                            stream: ms);

                        // Optional: make the picture move and size with the cell
                        pic.Placement = PlacementType.MoveAndSize;
                    }

                    Console.WriteLine($"Inserted picture into worksheet '{sheet.Name}'.");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}