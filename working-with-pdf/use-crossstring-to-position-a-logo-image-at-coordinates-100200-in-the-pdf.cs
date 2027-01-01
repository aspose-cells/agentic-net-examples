using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfLogoExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input logo image and output PDF
            string logoPath = "logo.png";
            string outputPdfPath = "Result.pdf";

            // Verify that the logo image exists
            if (!File.Exists(logoPath))
            {
                Console.WriteLine($"Error: Logo image file not found at path \"{logoPath}\".");
                return;
            }

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPdfPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to prepare output directory:");
                Console.WriteLine(ex.Message);
                return;
            }

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // (Optional) Add some sample data to visualize the sheet
                sheet.Cells["A1"].PutValue("Sample Data");
                sheet.Cells["A2"].PutValue(123);
                sheet.Cells["B1"].PutValue("More Data");
                sheet.Cells["B2"].PutValue(456);

                // Add the logo picture to the worksheet
                int pictureIndex = sheet.Pictures.Add(0, 0, logoPath);
                Picture logoPicture = sheet.Pictures[pictureIndex];

                // Position the picture using point coordinates (approx. 1 point = 1/72 inch)
                // Desired coordinates: (X = 100 points, Y = 200 points)
                // Picture.Left and Top are integer properties (pixels), so cast the values.
                logoPicture.Left = (int)100;   // X coordinate
                logoPicture.Top = (int)200;    // Y coordinate

                // Optionally, set the picture size (width & height in points)
                // logoPicture.Width = 150;
                // logoPicture.Height = 80;

                // Prepare PDF save options (default options are sufficient for this demo)
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Save the workbook as PDF
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF successfully created at \"{Path.GetFullPath(outputPdfPath)}\".");
                Console.WriteLine("The logo image has been positioned at (100, 200) points on the PDF page.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the PDF:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}