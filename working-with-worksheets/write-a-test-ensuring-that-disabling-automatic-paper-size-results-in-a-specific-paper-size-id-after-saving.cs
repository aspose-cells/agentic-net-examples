using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPaperSizeTest
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "test_auto_paper_size.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Set a specific paper size (e.g., A5)
                sheet.PageSetup.PaperSize = PaperSizeType.PaperA5;

                // 3. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // 4. Verify the file was created before loading
                if (!File.Exists(outputPath))
                {
                    throw new FileNotFoundException($"The file '{outputPath}' was not found after saving.");
                }

                // 5. Reload the workbook to verify persisted settings
                Workbook loaded = new Workbook(outputPath);
                Worksheet loadedSheet = loaded.Worksheets[0];
                PageSetup loadedSetup = loadedSheet.PageSetup;

                // 6. Retrieve the paper size after reload
                PaperSizeType paperSize = loadedSetup.PaperSize;

                // 7. Output the verification results
                Console.WriteLine($"PaperSize after reload: {paperSize} (ID = {(int)paperSize})");

                // 8. Simple assertion logic (throws if the expectation is not met)
                if (paperSize != PaperSizeType.PaperA5)
                {
                    throw new InvalidOperationException($"Paper size ID mismatch. Expected PaperA5, got {paperSize}.");
                }

                Console.WriteLine("Test passed: specific paper size persisted correctly.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Test failed: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}