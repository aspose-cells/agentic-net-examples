using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace InsertLogoAndFreezeRows
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these if necessary
            string logoPath = "logo.png";                     // Path to the logo image file
            string outputPath = "BrandedWorkbook.xlsx";       // Path where the workbook will be saved

            // Verify that the logo image exists
            if (!File.Exists(logoPath))
            {
                Console.WriteLine($"Error: Logo image not found at '{Path.GetFullPath(logoPath)}'.");
                return;
            }

            try
            {
                // 1. Create a new workbook (empty Excel file)
                Workbook workbook = new Workbook();

                // 2. Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // 3. Insert the logo picture at cell A1 (row 0, column 0)
                //    Pictures.Add returns the index of the inserted picture.
                int pictureIndex = worksheet.Pictures.Add(0, 0, logoPath);
                Picture logoPicture = worksheet.Pictures[pictureIndex];

                // Optional: adjust picture size or position if needed
                // Example: logoPicture.IsAutoSize = true;

                // 4. Freeze the top rows that contain the logo.
                //    Here we freeze the first 5 rows.
                int rowsToFreeze = 5;
                worksheet.FreezePanes(rowsToFreeze, 0, rowsToFreeze, 0);

                // 5. Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // 6. Save the workbook to the specified output file.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook successfully created and saved to '{Path.GetFullPath(outputPath)}'.");
                Console.WriteLine($"Logo inserted at A1 and the first {rowsToFreeze} rows are frozen.");
            }
            catch (Exception ex)
            {
                // Report any runtime errors.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}