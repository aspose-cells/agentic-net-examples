using System;
using System.IO;
using System.Security.Cryptography;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace VerifyPngChecksum
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            //   1. Path to the source workbook (e.g., input.xlsx)
            //   2. Expected SHA‑256 checksum of the generated PNG (hex string, case‑insensitive)
            //   3. (Optional) Path for the generated PNG file
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: VerifyPngChecksum <workbookPath> <expectedSha256> [outputPngPath]");
                return;
            }

            string workbookPath = args[0];
            string expectedChecksum = args[1];
            string outputPngPath = args.Length >= 3 ? args[2] : "worksheet.png";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found: {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                Worksheet worksheet = workbook.Worksheets[0]; // use the first worksheet

                // Configure image options for PNG output
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    SaveFormat = SaveFormat.Png,
                    OnePagePerSheet = true
                };

                // Render the worksheet to a PNG file
                SheetRender sheetRender = new SheetRender(worksheet, imgOptions);
                // Assuming the worksheet fits on a single page; otherwise iterate over pages
                sheetRender.ToImage(0, outputPngPath);
                Console.WriteLine($"Worksheet rendered to PNG: {outputPngPath}");

                // Compute SHA‑256 checksum of the generated PNG
                string actualChecksum = ComputeSha256(outputPngPath);
                Console.WriteLine($"Computed SHA‑256: {actualChecksum}");

                // Compare with the expected checksum
                if (string.Equals(actualChecksum, expectedChecksum, StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine("Checksum verification PASSED.");
                }
                else
                {
                    Console.WriteLine("Checksum verification FAILED.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static string ComputeSha256(string filePath)
        {
            using (FileStream stream = File.OpenRead(filePath))
            using (SHA256 sha256 = SHA256.Create())
            {
                byte[] hash = sha256.ComputeHash(stream);
                return BitConverter.ToString(hash).Replace("-", "").ToLowerInvariant();
            }
        }
    }
}