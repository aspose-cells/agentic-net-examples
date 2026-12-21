// Title: Export only the active worksheet to HTML using Aspose.Cells for .NET (C# example)
// Common Searches: Aspose.Cells C# export active worksheet to HTML file | How to save only the selected sheet as HTML with HtmlSaveOptions | Set ExportActiveWorksheetOnly true in Aspose.Cells .NET | Generate HTML for a single worksheet in a workbook using Aspose.Cells | C# code to export the currently active sheet to HTML with grid lines | Aspose.Cells HtmlSaveOptions example for active sheet export
// Tags: Aspose.Cells HtmlSaveOptions ExportActiveWorksheetOnly C# | single worksheet HTML export .NET | active sheet HTML conversion Aspose.Cells | HtmlSaveOptions grid lines configuration C# | C# workbook to HTML active sheet only | Aspose.Cells generate HTML from specific worksheet

using System;
using System.IO;
using Aspose.Cells;

namespace ExportActiveWorksheetHtml
{
    // The sample loads an existing workbook or creates one with two worksheets, sets the second worksheet as the active sheet, configures HtmlSaveOptions with ExportActiveWorksheetOnly=true (including grid lines and excluding hidden sheets), and saves only the active worksheet to an HTML file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook and output HTML file
            string inputPath = "input.xlsx";
            string outputPath = "activeWorksheet.html";

            try
            {
                // Load an existing workbook if it exists; otherwise create a sample workbook
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a sample workbook with two worksheets.");
                    workbook = new Workbook();

                    // First worksheet with sample data
                    Worksheet sheet1 = workbook.Worksheets[0];
                    sheet1.Name = "Sheet1";
                    sheet1.Cells["A1"].PutValue("Sheet1 Header");
                    sheet1.Cells["A2"].PutValue(100);
                    sheet1.Cells["B2"].PutValue(200);

                    // Second worksheet with sample data
                    Worksheet sheet2 = workbook.Worksheets.Add("Sheet2");
                    sheet2.Cells["A1"].PutValue("Sheet2 Header");
                    sheet2.Cells["A2"].PutValue(300);
                    sheet2.Cells["B2"].PutValue(400);
                }

                // Set the second worksheet as the active one (index is zero‑based)
                if (workbook.Worksheets.Count > 1)
                {
                    workbook.Worksheets.ActiveSheetIndex = 1;
                    Console.WriteLine($"Active worksheet set to \"{workbook.Worksheets[1].Name}\".");
                }
                else
                {
                    Console.WriteLine("Workbook contains only one worksheet; it will be exported.");
                }

                // Configure HtmlSaveOptions to export only the active worksheet
                HtmlSaveOptions htmlSaveOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = true,
                    ExportGridLines = true,
                    ExportHiddenWorksheet = false
                };

                // Save the workbook as HTML using the configured options
                Console.WriteLine($"Saving active worksheet to HTML file \"{outputPath}\"...");
                workbook.Save(outputPath, htmlSaveOptions);

                Console.WriteLine("Export completed successfully.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors; do not hide failures
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
