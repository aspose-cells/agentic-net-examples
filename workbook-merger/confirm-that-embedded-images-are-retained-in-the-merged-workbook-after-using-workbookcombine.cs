using System;
using System.IO;
using Aspose.Cells;

namespace EmbeddedImagesCombineCheck
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for temporary workbooks
                string wb1Path = "Workbook1.xlsx";
                string wb2Path = "Workbook2.xlsx";
                string combinedPath = "CombinedWorkbook.xlsx";

                // Create first workbook with an embedded image
                Workbook wb1 = new Workbook();
                Worksheet ws1 = wb1.Worksheets[0];
                ws1.Name = "Sheet1";
                AddSamplePicture(ws1, "Image1.png", 0, 0); // top‑left cell A1
                wb1.Save(wb1Path, SaveFormat.Xlsx);
                Console.WriteLine($"Created {wb1Path} with {ws1.Pictures.Count} picture(s).");

                // Create second workbook with an embedded image
                Workbook wb2 = new Workbook();
                Worksheet ws2 = wb2.Worksheets[0];
                ws2.Name = "Sheet2";
                AddSamplePicture(ws2, "Image2.png", 2, 2); // cell C3
                wb2.Save(wb2Path, SaveFormat.Xlsx);
                Console.WriteLine($"Created {wb2Path} with {ws2.Pictures.Count} picture(s).");

                // Verify that the source files exist before loading
                if (!File.Exists(wb1Path) || !File.Exists(wb2Path))
                {
                    Console.WriteLine("One or both source workbook files are missing.");
                    return;
                }

                // Load the workbooks (could also reuse wb1 and wb2 objects)
                Workbook source1 = new Workbook(wb1Path);
                Workbook source2 = new Workbook(wb2Path);

                // Combine the second workbook into the first
                source1.Combine(source2);
                source1.Save(combinedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Combined workbook saved as {combinedPath}.");

                // Verify that embedded images are retained
                int totalPictures = 0;
                foreach (Worksheet ws in source1.Worksheets)
                {
                    totalPictures += ws.Pictures.Count;
                }

                // Expected picture count is sum of original pictures (2)
                int expectedPictures = 2;

                Console.WriteLine($"Total pictures after combine: {totalPictures}");
                if (totalPictures == expectedPictures)
                {
                    Console.WriteLine("SUCCESS: All embedded images are retained in the merged workbook.");
                }
                else
                {
                    Console.WriteLine($"FAILURE: Expected {expectedPictures} pictures, but found {totalPictures}.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }

        /// <summary>
        /// Adds a sample PNG picture to the specified worksheet.
        /// If the image file does not exist, a 1x1 pixel PNG is generated and saved.
        /// </summary>
        /// <param name="worksheet">Target worksheet.</param>
        /// <param name="imageFileName">File name for the image (saved alongside the executable).</param>
        /// <param name="row">Zero‑based row index where the picture will be placed.</param>
        /// <param name="column">Zero‑based column index where the picture will be placed.</param>
        private static void AddSamplePicture(Worksheet worksheet, string imageFileName, int row, int column)
        {
            EnsureDummyImage(imageFileName);

            // Load image into a memory stream and add to the worksheet
            using (FileStream imgStream = new FileStream(imageFileName, FileMode.Open, FileAccess.Read))
            {
                // The Add method places the picture with its top‑left corner at the specified cell
                worksheet.Pictures.Add(row, column, imgStream);
            }
        }

        /// <summary>
        /// Creates a minimal PNG file (1x1 pixel) if the specified file does not exist.
        /// </summary>
        /// <param name="path">File path to create.</param>
        private static void EnsureDummyImage(string path)
        {
            if (File.Exists(path))
                return;

            // Base64‑encoded 1x1 transparent PNG
            const string base64Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK9cAAAAASUVORK5CYII=";
            byte[] pngBytes = Convert.FromBase64String(base64Png);
            File.WriteAllBytes(path, pngBytes);
        }
    }
}