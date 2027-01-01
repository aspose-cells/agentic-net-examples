// Title: How to export a workbook to HTML without hidden worksheets using Aspose.Cells for .NET (ExportHiddenWorksheet = false)
// Common Searches: Aspose.Cells C# export workbook to HTML exclude hidden sheets | How to set ExportHiddenWorksheet false in HtmlSaveOptions for HTML export | Check that hidden worksheet is not in generated HTML using Aspose.Cells | C# example to verify hidden sheet omission after saving as HTML | Aspose.Cells hide invisible worksheets from HTML output
// Tags: HtmlSaveOptions hide hidden worksheets | Aspose.Cells export visible sheets only | C# verify hidden sheet exclusion from HTML | Workbook to HTML without hidden sheets | ExportHiddenWorksheet setting usage Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace HiddenWorksheetHtmlExportCheck
{
    // The sample creates a workbook with one visible and one hidden worksheet, configures HtmlSaveOptions with ExportHiddenWorksheet set to false, saves the workbook as HTML, reads the output file, and confirms that the visible sheet name appears while the hidden sheet name does not, indicating successful omission of hidden worksheets.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated HTML file
            string htmlOutputPath = "ExportedWorkbook.html";

            try
            {
                // 1. Create a new workbook and add data to two worksheets
                Workbook workbook = new Workbook();

                // First (visible) worksheet
                Worksheet visibleSheet = workbook.Worksheets[0];
                visibleSheet.Name = "VisibleSheet";
                visibleSheet.Cells["A1"].PutValue("This sheet is visible.");

                // Second worksheet that will be hidden
                int hiddenIndex = workbook.Worksheets.Add();
                Worksheet hiddenSheet = workbook.Worksheets[hiddenIndex];
                hiddenSheet.Name = "HiddenSheet";
                hiddenSheet.Cells["A1"].PutValue("You should not see this in HTML.");
                // Hide the worksheet
                hiddenSheet.IsVisible = false;

                // 2. Configure HTML save options: do NOT export hidden worksheets
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportHiddenWorksheet = false, // critical setting for the test
                    ExportGridLines = true,
                    ExportHeadings = true
                };

                // 3. Save the workbook as HTML using the configured options
                workbook.Save(htmlOutputPath, htmlOptions);

                // 4. Load the generated HTML and verify that the hidden worksheet name is absent
                if (File.Exists(htmlOutputPath))
                {
                    string htmlContent = File.ReadAllText(htmlOutputPath);

                    bool hiddenSheetFound = htmlContent.IndexOf(hiddenSheet.Name, StringComparison.OrdinalIgnoreCase) >= 0;
                    bool visibleSheetFound = htmlContent.IndexOf(visibleSheet.Name, StringComparison.OrdinalIgnoreCase) >= 0;

                    Console.WriteLine("=== Verification Result ===");
                    Console.WriteLine($"HTML file generated at: {Path.GetFullPath(htmlOutputPath)}");
                    Console.WriteLine($"Visible worksheet \"{visibleSheet.Name}\" present in HTML: {visibleSheetFound}");
                    Console.WriteLine($"Hidden worksheet \"{hiddenSheet.Name}\" present in HTML: {hiddenSheetFound}");

                    if (visibleSheetFound && !hiddenSheetFound)
                    {
                        Console.WriteLine("SUCCESS: Hidden worksheet was correctly omitted from the HTML output.");
                    }
                    else
                    {
                        Console.WriteLine("FAILURE: Hidden worksheet handling did not work as expected.");
                    }
                }
                else
                {
                    Console.WriteLine($"Error: HTML file was not created at expected path: {htmlOutputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Optional cleanup: delete the generated HTML file
                // if (File.Exists(htmlOutputPath)) File.Delete(htmlOutputPath);
            }
        }
    }
}
