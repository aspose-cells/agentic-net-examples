// Title: Export a workbook to HTML without hidden worksheets using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export workbook to HTML excluding hidden sheets | how to hide hidden worksheets from HTML output with HtmlSaveOptions | verify that hidden worksheets are not included in HTML export using Aspose.Cells | sample code for ExportHiddenWorksheet false in Aspose.Cells .NET | check visible sheet content after HTML export in Aspose.Cells
// Tags: HtmlSaveOptions ExportHiddenWorksheet false | exclude hidden worksheets Aspose.Cells HTML export | export visible worksheets only C# | Aspose.Cells HTML export verification | hidden sheet omission Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace ExportHiddenWorksheetDemo
{
    // The example creates a workbook containing one visible and one hidden worksheet, sets HtmlSaveOptions.ExportHiddenWorksheet to false, saves the workbook as HTML, reads the generated file, and confirms that content from the visible sheet is present while content from the hidden sheet is omitted, indicating successful exclusion of hidden worksheets during HTML export.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths
            string outputFolder = Path.Combine(Directory.GetCurrentDirectory(), "ExportResult");
            string htmlFilePath = Path.Combine(outputFolder, "WorkbookExport.html");

            // Ensure clean output folder
            try
            {
                if (Directory.Exists(outputFolder))
                    Directory.Delete(outputFolder, true);
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to prepare output folder: {ex.Message}");
                return;
            }

            // 1. Create a workbook with one visible and one hidden worksheet
            Workbook workbook = new Workbook();

            // Visible worksheet
            Worksheet visibleWs = workbook.Worksheets[0];
            visibleWs.Name = "VisibleSheet";
            visibleWs.Cells["A1"].PutValue("Visible Content");

            // Hidden worksheet
            Worksheet hiddenWs = workbook.Worksheets.Add("HiddenSheet");
            hiddenWs.IsVisible = false; // Mark as hidden
            hiddenWs.Cells["A1"].PutValue("Hidden Content");

            // 2. Configure HtmlSaveOptions (use only supported properties)
            HtmlSaveOptions saveOptions = new HtmlSaveOptions
            {
                ExportHiddenWorksheet = false,          // Do NOT export hidden worksheets
                ExportActiveWorksheetOnly = false,      // Export the whole workbook
                ExportGridLines = true,                 // Show grid lines
                ExportRowColumnHeadings = true          // Export row/column headings
                // ExportImagesAsBase64String property is not available in this version
            };

            // 3. Save the workbook to HTML
            try
            {
                workbook.Save(htmlFilePath, saveOptions);
                Console.WriteLine($"Workbook exported to HTML at: {htmlFilePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during HTML export: {ex.Message}");
                return;
            }

            // 4. Verify the exported HTML content
            string htmlContent;
            try
            {
                if (!File.Exists(htmlFilePath))
                {
                    Console.WriteLine("Exported HTML file not found.");
                    return;
                }

                htmlContent = File.ReadAllText(htmlFilePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read exported HTML file: {ex.Message}");
                return;
            }

            bool containsVisible = htmlContent.Contains("Visible Content");
            bool containsHidden = htmlContent.Contains("Hidden Content");

            Console.WriteLine();
            Console.WriteLine("Verification Results:");
            Console.WriteLine($"- Visible sheet content present: {(containsVisible ? "YES" : "NO")}");
            Console.WriteLine($"- Hidden sheet content present: {(containsHidden ? "YES (FAIL)" : "NO (PASS)")}");

            if (containsVisible && !containsHidden)
            {
                Console.WriteLine("\nTest PASSED: ExportHiddenWorksheet = false correctly hides hidden sheets while preserving visible content.");
            }
            else
            {
                Console.WriteLine("\nTest FAILED: Unexpected content visibility in exported HTML.");
            }
        }
    }
}
