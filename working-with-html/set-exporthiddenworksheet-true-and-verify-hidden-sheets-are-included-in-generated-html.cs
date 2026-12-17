// Title: How to export hidden worksheets to HTML with Aspose.Cells for .NET and confirm their inclusion
// Common Searches: Aspose.Cells C# export hidden worksheet to HTML using HtmlSaveOptions | Set ExportHiddenWorksheet true and check hidden sheet content in generated HTML | Include hidden Excel sheets when saving as HTML with Aspose.Cells .NET | Verify hidden worksheet data appears in HTML output using Aspose.Cells | C# code to save workbook as HTML and ensure hidden sheets are exported
// Tags: HtmlSaveOptions ExportHiddenWorksheet | Aspose.Cells hidden worksheet HTML export | C# verify hidden sheet in HTML output | Aspose.Cells workbook to HTML with hidden sheets | export hidden Excel sheet to HTML .NET

using System;
using System.IO;
using Aspose.Cells;

namespace ExportHiddenWorksheetDemo
{
    // Creates a workbook with a visible and a hidden worksheet, sets HtmlSaveOptions.ExportHiddenWorksheet to true, saves the workbook as HTML, and then reads the generated file to verify that the hidden sheet's header and value are present in the output.
    class Program
    {
        static void Main(string[] args)
        {
            // Output HTML file path
            string outputHtmlPath = "WorkbookWithHiddenSheet.html";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and populate two worksheets
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // First (visible) worksheet
                Worksheet visibleSheet = workbook.Worksheets[0];
                visibleSheet.Name = "VisibleSheet";
                visibleSheet.Cells["A1"].PutValue("Visible Sheet Header");
                visibleSheet.Cells["A2"].PutValue("VisibleSheetValue");

                // Second worksheet that will be hidden
                int hiddenSheetIndex = workbook.Worksheets.Add();
                Worksheet hiddenSheet = workbook.Worksheets[hiddenSheetIndex];
                hiddenSheet.Name = "HiddenSheet";
                hiddenSheet.Cells["A1"].PutValue("Hidden Sheet Header");
                hiddenSheet.Cells["A2"].PutValue("HiddenSheetValue");

                // Hide the second worksheet
                hiddenSheet.IsVisible = false; // hide sheet

                // ------------------------------------------------------------
                // 2. Configure HtmlSaveOptions to export hidden worksheets
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportHiddenWorksheet = true,          // include hidden sheets
                    ExportGridLines = true,
                    ExportRowColumnHeadings = true,        // replaces obsolete ExportHeadings
                    CreateDirectory = true                 // ensure attached files directory exists
                };

                // ------------------------------------------------------------
                // 3. Save the workbook as HTML using the configured options
                // ------------------------------------------------------------
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"Workbook saved to HTML at: {Path.GetFullPath(outputHtmlPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during workbook creation or HTML export: " + ex.Message);
                return;
            }

            // ------------------------------------------------------------
            // 4. Verify that the hidden worksheet content is present in the HTML
            // ------------------------------------------------------------
            try
            {
                if (!File.Exists(outputHtmlPath))
                {
                    Console.WriteLine("Verification failed: HTML file was not created.");
                    return;
                }

                string htmlContent = File.ReadAllText(outputHtmlPath);

                bool containsHiddenHeader = htmlContent.Contains("Hidden Sheet Header");
                bool containsHiddenValue = htmlContent.Contains("HiddenSheetValue");

                if (containsHiddenHeader && containsHiddenValue)
                {
                    Console.WriteLine("Verification succeeded: Hidden worksheet data is present in the generated HTML.");
                }
                else
                {
                    Console.WriteLine("Verification failed: Hidden worksheet data was NOT found in the generated HTML.");
                    Console.WriteLine($"Header found: {containsHiddenHeader}, Value found: {containsHiddenValue}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during verification: " + ex.Message);
            }
        }
    }
}
