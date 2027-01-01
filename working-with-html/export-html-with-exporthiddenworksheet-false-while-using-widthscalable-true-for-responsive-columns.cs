// Title: Export Excel to HTML without hidden worksheets and enable responsive column widths using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# hide hidden worksheets when saving to HTML | Enable column width scaling in HTML export with Aspose.Cells | Example of using ExportHiddenWorksheet = false in HtmlSaveOptions | How to get responsive HTML columns from Excel using WidthScalable | Save Excel as HTML with images embedded as base64 using Aspose.Cells
// Tags: HtmlSaveOptions ExportHiddenWorksheet property | HtmlSaveOptions WidthScalable setting | Aspose.Cells embed images as base64 in HTML | Aspose.Cells exclude hidden worksheets in HTML export | responsive column widths in Aspose.Cells HTML output

using System;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The sample loads or creates an Excel workbook, adds a visible and a hidden worksheet, configures HtmlSaveOptions with ExportHiddenWorksheet set to false, WidthScalable set to true, and ExportImagesAsBase64 enabled, then saves the workbook as an HTML file with responsive column widths and no hidden sheets.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input Excel file (replace with your actual file if needed)
                string inputPath = "input.xlsx";

                // Create a workbook. If the file does not exist, a new workbook will be created.
                Workbook workbook = File.Exists(inputPath) ? new Workbook(inputPath) : new Workbook();

                // -------------------------------------------------
                // Prepare sample data and a hidden worksheet
                // -------------------------------------------------
                // Ensure at least two worksheets exist
                if (workbook.Worksheets.Count < 2)
                {
                    workbook.Worksheets.Add();
                }

                // First worksheet – visible
                Worksheet visibleSheet = workbook.Worksheets[0];
                visibleSheet.Name = "VisibleSheet";
                visibleSheet.Cells["A1"].PutValue("Product");
                visibleSheet.Cells["B1"].PutValue("Price");
                visibleSheet.Cells["A2"].PutValue("Apple");
                visibleSheet.Cells["B2"].PutValue(1.20);
                visibleSheet.Cells["A3"].PutValue("Banana");
                visibleSheet.Cells["B3"].PutValue(0.80);

                // Second worksheet – hidden
                Worksheet hiddenSheet = workbook.Worksheets[1];
                hiddenSheet.Name = "HiddenSheet";
                hiddenSheet.IsVisible = false; // Hide the worksheet
                hiddenSheet.Cells["A1"].PutValue("Secret");
                hiddenSheet.Cells["A2"].PutValue("TopSecretData");

                // -------------------------------------------------
                // Configure HTML save options
                // -------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Do NOT export hidden worksheets
                    ExportHiddenWorksheet = false,

                    // Enable responsive column widths (scalable)
                    WidthScalable = true,

                    // Optional: make the output folder for images (if any) explicit
                    ExportImagesAsBase64 = true
                };

                // Output HTML file path
                string outputHtmlPath = "ExportedWorkbook.html";

                // Save the workbook to HTML with the configured options
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine($"HTML export completed successfully.\nFile saved to: {outputHtmlPath}");
                Console.WriteLine("ExportHiddenWorksheet = false, WidthScalable = true");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during HTML export:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
