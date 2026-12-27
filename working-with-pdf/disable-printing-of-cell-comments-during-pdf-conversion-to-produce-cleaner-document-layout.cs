using System;
using System.IO;
using Aspose.Cells;

namespace DisableCommentsPdfConversion
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file. Change as needed.
            string sourcePath = "SampleWithComments.xlsx";
            // Path for the resulting PDF file.
            string outputPath = "ResultWithoutComments.pdf";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook with cell comments (if the source file
                //    does not exist). This ensures the program works out‑of‑the‑box.
                // -----------------------------------------------------------------
                if (!File.Exists(sourcePath))
                {
                    CreateSampleWorkbookWithComments(sourcePath);
                    Console.WriteLine($"Sample workbook created at '{sourcePath}'.");
                }

                // -----------------------------------------------------------------
                // 2. Load the workbook.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(sourcePath);

                // -----------------------------------------------------------------
                // 3. Remove all comments before saving to PDF.
                //    This achieves the same effect as disabling comment printing.
                // -----------------------------------------------------------------
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    ws.Comments.Clear();
                }

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF.
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Pdf);
                Console.WriteLine($"PDF saved successfully without comments at '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Creates a simple workbook containing a few cells and comments.
        /// This helper is used only when the expected source file does not exist.
        /// </summary>
        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbookWithComments(string filePath)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Populate some data.
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(1.20);
                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(0.80);

                // Add comments to a couple of cells.
                int commentIndexA2 = ws.Comments.Add("A2");
                ws.Comments[commentIndexA2].Note = "Fresh and crispy.";
                int commentIndexB3 = ws.Comments.Add("B3");
                ws.Comments[commentIndexB3].Note = "Ripe bananas.";

                // Save the workbook.
                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.Message);
                throw;
            }
        }
    }
}