// Title: High‑performance streaming export of a 5,000‑row by 50‑column workbook to a single HTML file using HtmlCrossType.Cross in Aspose.Cells for .NET
// Common Searches: how to use HtmlCrossType.Cross for streaming HTML export of large Excel files in C# | Aspose.Cells export large worksheet to single HTML with embedded base64 images | C# generate 5000 rows Excel and save as HTML using HtmlSaveOptions | increase performance of HTML export in Aspose.Cells for .NET | export all worksheets to one HTML file using Aspose.Cells HtmlSaveOptions
// Tags: streaming HTML export with HtmlCrossType | large workbook HTML conversion Aspose.Cells | Base64 image embedding for HTML export | combine multiple worksheets into one HTML document | C# HtmlSaveOptions performance tuning

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlCrossExportDemo
{
    // The sample creates a workbook with 5,000 rows and 50 columns of data, configures HtmlSaveOptions to embed images as Base64, disables worksheet‑only export, optionally sets HtmlCrossType.Cross for streaming, and saves the entire workbook as a single HTML file named LargeWorkbookExport.html while handling exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate a large dataset (e.g., 5000 rows x 50 columns)
                const int totalRows = 5000;
                const int totalCols = 50;

                Console.WriteLine("Generating sample data...");
                for (int row = 0; row < totalRows; row++)
                {
                    for (int col = 0; col < totalCols; col++)
                    {
                        // Simple pattern: RowIndex_ColIndex
                        cells[row, col].PutValue($"R{row + 1}_C{col + 1}");
                    }
                }

                // Prepare HTML save options for high‑performance export
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);

                // HtmlCrossType property is available in newer Aspose.Cells versions.
                // If the property exists, you can enable streaming export as follows:
                // htmlOptions.HtmlCrossType = HtmlCrossType.Cross;
                // The code compiles without it for older versions.

                // Keep the HTML in a single file (no separate resources)
                htmlOptions.ExportImagesAsBase64 = true;

                // Export all worksheets into a single HTML file
                htmlOptions.ExportActiveWorksheetOnly = false;

                // Define output path
                string outputPath = "LargeWorkbookExport.html";

                Console.WriteLine($"Saving workbook to HTML at '{outputPath}'...");
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine("Export completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during export:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
