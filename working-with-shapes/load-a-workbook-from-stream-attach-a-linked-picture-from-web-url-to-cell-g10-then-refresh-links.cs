using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Path to the source workbook file (can be any existing Excel file)
        const string inputPath = "input.xlsx";
        // Path where the modified workbook will be saved
        const string outputPath = "output.xlsx";
        // URL of the image to be linked
        const string imageUrl = "https://example.com/sample-image.jpg";

        // Validate input file existence
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from a file stream
            using (FileStream fs = new FileStream(inputPath, FileMode.Open, FileAccess.Read))
            {
                Workbook workbook = new Workbook(fs);

                // Access the first worksheet (or any specific worksheet as needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Determine the target cell (G10). Row and column indices are zero‑based.
                int targetRow = 9;   // Row 10 -> index 9
                int targetColumn = 6; // Column G -> index 6

                // Define picture size in pixels (adjust as required)
                int pictureHeight = 200;
                int pictureWidth = 200;

                // Add a linked picture that points to the external URL.
                Picture linkedPic = worksheet.Shapes.AddLinkedPicture(
                    targetRow,
                    targetColumn,
                    pictureHeight,
                    pictureWidth,
                    imageUrl);

                // Place the picture inside the cell rather than over cells
                linkedPic.IsPlacedInCell = true;

                // Refresh all external links (including linked pictures)
                workbook.RefreshAll();

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}