// Title: Insert a linked picture from a web URL into cell G10 of an Excel workbook loaded from a stream using Aspose.Cells for .NET
// Common Searches: how to add a linked image to a specific cell in an Excel file with Aspose.Cells C# | load Excel workbook from FileStream and embed web picture using Aspose.Cells .NET | refresh linked pictures after inserting them with Aspose.Cells | C# code to insert external image URL into an Excel worksheet with Aspose.Cells | Aspose.Cells programmatically anchor a picture to cell G10
// Tags: linked picture insertion Aspose.Cells .NET | workbook loading from FileStream Aspose.Cells | refresh all links Aspose.Cells | cell anchored image G10 Aspose.Cells | external URL image embedding Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example loads an Excel workbook from a file stream, adds a linked picture sourced from a web URL and anchored to cell G10 with a 200x200 pixel size, refreshes all linked resources, and saves the modified workbook to the specified output path using Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Expect two arguments: input workbook path and output workbook path
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: Program.exe <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Load the workbook from a file stream
            using (FileStream inputStream = new FileStream(inputPath, FileMode.Open, FileAccess.Read))
            {
                Workbook workbook = new Workbook(inputStream);

                // Work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Target cell G10 (row index 9, column index 6)
                int topRow = 9;
                int leftColumn = 6;

                // Desired picture size in pixels
                int pictureHeight = 200;
                int pictureWidth = 200;

                // URL of the image to be linked
                string imageUrl = "https://example.com/sample.jpg";

                // Add a linked picture anchored to the specified cell
                worksheet.Shapes.AddLinkedPicture(topRow, leftColumn, pictureHeight, pictureWidth, imageUrl);

                // Refresh all linked resources (pictures, external data, etc.)
                workbook.RefreshAll();

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
