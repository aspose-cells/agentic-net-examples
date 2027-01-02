using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPixelComparison
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string workbookPath = "input.xlsx";
            string generatedImagePath = "generated.png";
            string baselineImagePath = "baseline.png";

            try
            {
                // ------------------------------------------------------------
                // 1. Render the first worksheet of the workbook to a PNG image
                // ------------------------------------------------------------
                if (!File.Exists(workbookPath))
                    throw new FileNotFoundException($"Workbook file not found: {workbookPath}");

                Workbook workbook = new Workbook(workbookPath);
                Worksheet sheet = workbook.Worksheets[0];

                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                SheetRender renderer = new SheetRender(sheet, imgOptions);
                // Render only the first page (index 0)
                renderer.ToImage(0, generatedImagePath);
                Console.WriteLine($"Generated image saved to: {generatedImagePath}");

                // ------------------------------------------------------------
                // 2. Load generated image and baseline reference image as byte arrays
                // ------------------------------------------------------------
                if (!File.Exists(generatedImagePath))
                    throw new FileNotFoundException($"Generated image not found: {generatedImagePath}");
                if (!File.Exists(baselineImagePath))
                    throw new FileNotFoundException($"Baseline image not found: {baselineImagePath}");

                byte[] generatedBytes;
                byte[] baselineBytes;

                try
                {
                    generatedBytes = File.ReadAllBytes(generatedImagePath);
                    baselineBytes = File.ReadAllBytes(baselineImagePath);
                }
                catch (Exception ioEx)
                {
                    Console.WriteLine("Error reading image files:");
                    Console.WriteLine(ioEx.Message);
                    return;
                }

                // ------------------------------------------------------------
                // 3. Verify file sizes match (basic sanity check before byte‑wise compare)
                // ------------------------------------------------------------
                if (generatedBytes.Length != baselineBytes.Length)
                {
                    Console.WriteLine("Image size mismatch:");
                    Console.WriteLine($"Generated image size: {generatedBytes.Length} bytes");
                    Console.WriteLine($"Baseline image size:  {baselineBytes.Length} bytes");
                    return;
                }

                // ------------------------------------------------------------
                // 4. Byte‑by‑byte comparison (acts as pixel‑by‑pixel for PNG files)
                // ------------------------------------------------------------
                long diffByteCount = 0;
                for (int i = 0; i < generatedBytes.Length; i++)
                {
                    if (generatedBytes[i] != baselineBytes[i])
                        diffByteCount++;
                }

                // ------------------------------------------------------------
                // 5. Report results
                // ------------------------------------------------------------
                long totalBytes = generatedBytes.Length;
                double diffPercentage = (double)diffByteCount / totalBytes * 100.0;

                Console.WriteLine($"Total bytes compared: {totalBytes:N0}");
                Console.WriteLine($"Different bytes:      {diffByteCount:N0}");
                Console.WriteLine($"Difference percentage: {diffPercentage:F4}%");

                if (diffByteCount == 0)
                {
                    Console.WriteLine("Images are identical.");
                }
                else
                {
                    Console.WriteLine("Images differ.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}