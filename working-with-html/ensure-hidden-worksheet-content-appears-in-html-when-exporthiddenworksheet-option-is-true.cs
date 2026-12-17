// Title: How to export hidden worksheets to HTML with Aspose.Cells HtmlSaveOptions in C#
// Common Searches: Aspose.Cells C# export hidden worksheet to HTML example | HtmlSaveOptions ExportHiddenWorksheet true not showing hidden sheet | Save Excel workbook with hidden sheets as HTML using Aspose.Cells .NET | Verify hidden worksheet content in generated HTML with Aspose.Cells | C# code to include hidden Excel sheets when converting to HTML
// Tags: Aspose.Cells HtmlSaveOptions ExportHiddenWorksheet | C# export hidden worksheet to HTML | Aspose.Cells hidden sheet HTML conversion | Excel to HTML with hidden worksheets C# | verify hidden sheet content in HTML output

using System;
using System.IO;
using Aspose.Cells;

namespace ExportHiddenWorksheetDemo
{
    // Demonstrates creating an Excel workbook with visible and hidden worksheets, configuring HtmlSaveOptions.ExportHiddenWorksheet to true, saving the workbook as an HTML file, and programmatically confirming that the hidden sheet's data appears in the generated HTML.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string workbookPath = "HiddenSheetDemo.xlsx";
            string htmlOutputPath = "HiddenSheetDemo.html";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook with two worksheets.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // First worksheet – visible
                Worksheet visibleSheet = workbook.Worksheets[0];
                visibleSheet.Name = "VisibleSheet";
                visibleSheet.Cells["A1"].PutValue("This is a visible sheet.");
                visibleSheet.Cells["A2"].PutValue(DateTime.Now);

                // Second worksheet – hidden
                int hiddenIndex = workbook.Worksheets.Add();
                Worksheet hiddenSheet = workbook.Worksheets[hiddenIndex];
                hiddenSheet.Name = "HiddenSheet";
                hiddenSheet.IsVisible = false; // Mark the sheet as hidden
                hiddenSheet.Cells["A1"].PutValue("This content is on a hidden sheet.");
                hiddenSheet.Cells["B2"].PutValue(12345);

                // Save the workbook to a file (optional, just to demonstrate persistence)
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{Path.GetFullPath(workbookPath)}'.");

                // ------------------------------------------------------------
                // 2. Configure HTML save options to export hidden worksheets.
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportHiddenWorksheet = true,   // Ensure hidden worksheets are exported
                    ExportGridLines = true,
                    ExportHeadings = true,
                    // PresentationPreference is not available in HtmlSaveOptions; default behavior is sufficient
                };

                // ------------------------------------------------------------
                // 3. Save the workbook as HTML using the configured options.
                // ------------------------------------------------------------
                workbook.Save(htmlOutputPath, htmlOptions);
                Console.WriteLine($"HTML file saved to '{Path.GetFullPath(htmlOutputPath)}'.");

                // ------------------------------------------------------------
                // 4. Verify that the hidden sheet content appears in the HTML.
                // ------------------------------------------------------------
                if (File.Exists(htmlOutputPath))
                {
                    string htmlContent = File.ReadAllText(htmlOutputPath);

                    bool visibleFound = htmlContent.Contains("This is a visible sheet.");
                    bool hiddenFound = htmlContent.Contains("This content is on a hidden sheet.");

                    Console.WriteLine();
                    Console.WriteLine("Verification Results:");
                    Console.WriteLine($"- Visible sheet text found: {(visibleFound ? "YES" : "NO")}");
                    Console.WriteLine($"- Hidden sheet text found: {(hiddenFound ? "YES" : "NO")}");

                    if (hiddenFound)
                    {
                        Console.WriteLine("Success: Hidden worksheet content is present in the exported HTML.");
                    }
                    else
                    {
                        Console.WriteLine("Failure: Hidden worksheet content is NOT present in the exported HTML.");
                    }
                }
                else
                {
                    Console.WriteLine("Error: HTML output file was not created.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
