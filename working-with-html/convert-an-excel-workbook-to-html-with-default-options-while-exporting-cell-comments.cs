using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace ExcelToHtmlWithComments
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output paths
            string inputPath = "input.xlsx";
            string outputPath = "output.html";

            try
            {
                // Ensure the input file exists; if not, create a sample workbook with a comment
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbookWithComment(inputPath);
                    Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(inputPath)}'.");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook '{inputPath}' loaded successfully.");

                // Configure HTML save options (default options are sufficient for exporting comments)
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);

                // Save the workbook as HTML
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook successfully converted to HTML at '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with some data and a cell comment.
        /// </summary>
        /// <param name="filePath">The file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbookWithComment(string filePath)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Add some data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Widget");
                cells["B2"].PutValue(19.99);
                cells["A3"].PutValue("Gadget");
                cells["B3"].PutValue(29.99);

                // Add a comment to cell B2
                int commentIndex = ws.Comments.Add("B2");
                Comment comment = ws.Comments[commentIndex];
                comment.Author = "Author";
                comment.Note = "This is the price of the Widget.";
                comment.HtmlNote = "Price includes tax.";

                // Save the workbook
                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Failed to create sample workbook:");
                Console.Error.WriteLine(ex.Message);
                throw;
            }
        }
    }
}