// Title: Load an Excel workbook, change cell B4 text, and save as HTML with a custom default font using Aspose.Cells for .NET
// Common Searches: how to update a specific cell in an Excel file and export to HTML with a custom font using Aspose.Cells C# | Aspose.Cells HtmlSaveOptions DefaultFontName example for Excel to HTML conversion | C# change B4 cell value then save workbook as HTML with grid lines Aspose.Cells | export Excel to HTML with base64 images and custom default font using Aspose.Cells | create a sample Excel workbook programmatically if file not found Aspose.Cells C#
// Tags: HtmlSaveOptions default font Aspose.Cells | modify worksheet cell value C# Aspose.Cells | export Excel to HTML with grid lines Aspose.Cells | embed images as base64 in HTML Aspose.Cells | programmatically create sample workbook Aspose.Cells | save workbook as HTML Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The sample program checks for an input.xlsx file, creates a simple workbook if missing, loads the workbook, updates cell B4 to "Modified Text", configures HtmlSaveOptions with Comic Sans MS as the default font, enables grid lines and base64 image embedding, and saves the result as output.html.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file names
            string inputPath = "input.xlsx";
            string outputPath = "output.html";

            try
            {
                // Ensure the input file exists; if not, create a simple workbook for demonstration
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // Load the workbook from the input file
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook '{inputPath}' loaded successfully.");

                // Access the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Modify the text of cell B4 (row index 3, column index 1)
                // You can use the cell name or numeric indexes
                Cell targetCell = worksheet.Cells["B4"];
                targetCell.PutValue("Modified Text");
                Console.WriteLine("Cell B4 text updated to 'Modified Text'.");

                // Configure HTML save options with a custom default font
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Set the default font that will be used for any text without an explicit font
                    DefaultFontName = "Comic Sans MS",
                    // Optional: make the HTML output more readable
                    ExportGridLines = true,
                    ExportImagesAsBase64 = true
                };

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook saved as HTML to '{outputPath}' with default font '{htmlOptions.DefaultFontName}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            ws.Cells["A1"].PutValue("Header 1");
            ws.Cells["B1"].PutValue("Header 2");
            ws.Cells["A2"].PutValue("Row 1, Col A");
            ws.Cells["B2"].PutValue("Row 1, Col B");
            ws.Cells["A3"].PutValue("Row 2, Col A");
            ws.Cells["B3"].PutValue("Row 2, Col B");
            ws.Cells["B4"].PutValue("Original Text");

            wb.Save(filePath, SaveFormat.Xlsx);
        }
    }
}
