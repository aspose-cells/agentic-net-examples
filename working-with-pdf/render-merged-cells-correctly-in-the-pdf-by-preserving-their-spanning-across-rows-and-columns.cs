using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace RenderMergedCellsPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputFile = "input.xlsx";
            string outputFile = "output.pdf";

            try
            {
                // Create a sample workbook with merged cells if the input file does not exist
                if (!File.Exists(inputFile))
                {
                    CreateSampleWorkbookWithMergedCells(inputFile);
                    Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(inputFile)}'.");
                }

                // Load the workbook (ensure the file exists before loading)
                Workbook workbook = new Workbook(inputFile);

                // Configure PDF save options (merged cells are rendered correctly by default)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example of optional settings:
                    // OnePagePerSheet = true,
                    // Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook as PDF using the configured options
                workbook.Save(outputFile, pdfOptions);
                Console.WriteLine($"PDF successfully saved to '{Path.GetFullPath(outputFile)}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while rendering merged cells to PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample Excel workbook containing merged cells for demonstration purposes.
        /// </summary>
        /// <param name="filePath">The full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbookWithMergedCells(string filePath)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = "MergedDemo";

                // Populate some data
                ws.Cells["A1"].PutValue("Header");
                ws.Cells["A2"].PutValue("Data 1");
                ws.Cells["A3"].PutValue("Data 2");
                ws.Cells["A4"].PutValue("Data 3");

                // Merge cells B1:D1 to create a spanning header
                ws.Cells.CreateRange("B1", "D1").Merge();
                ws.Cells["B1"].PutValue("Merged Header Across B-D");

                // Merge a block of cells B2:C3
                ws.Cells.CreateRange("B2", "C3").Merge();
                ws.Cells["B2"].PutValue("Merged Block");

                // Apply basic formatting to visualize the merged area
                Style mergedStyle = wb.CreateStyle();
                mergedStyle.HorizontalAlignment = TextAlignmentType.Center;
                mergedStyle.VerticalAlignment = TextAlignmentType.Center;
                mergedStyle.Font.IsBold = true;
                mergedStyle.ForegroundColor = System.Drawing.Color.LightYellow;
                mergedStyle.Pattern = BackgroundType.Solid;
                ws.Cells["B1"].SetStyle(mergedStyle);
                ws.Cells["B2"].SetStyle(mergedStyle);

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