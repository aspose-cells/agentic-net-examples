// Title: Export an Excel workbook to HTML while omitting hidden worksheets with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export hidden worksheets to HTML example | How to use HtmlSaveOptions ExportHiddenWorksheet false in .NET | Verify that hidden sheets are not included in HTML output using Aspose.Cells | Save Excel file as HTML without hidden sheets in C#
// Tags: Aspose.Cells HtmlSaveOptions ExportHiddenWorksheet | C# export workbook to HTML without hidden sheets | exclude hidden worksheets from HTML conversion Aspose.Cells | verify hidden worksheet omission in generated HTML | Aspose.Cells HTML export hidden sheet exclusion

using System;
using System.IO;
using Aspose.Cells;

namespace ExportHiddenWorksheetDemo
{
    // The sample creates a workbook with one visible and one hidden worksheet, sets the hidden sheet's IsVisible property to false, configures HtmlSaveOptions with ExportHiddenWorksheet = false, saves the workbook as an HTML file, and then reads the file to confirm that neither the hidden sheet name nor its cell data appear in the generated HTML.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the workbook and the generated HTML file
            string htmlOutputPath = "ExportHiddenWorksheetResult.html";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add worksheets
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Worksheet that will stay visible
                Worksheet visibleSheet = workbook.Worksheets[0];
                visibleSheet.Name = "VisibleSheet";
                visibleSheet.Cells["A1"].PutValue("This is a visible sheet.");
                visibleSheet.Cells["A2"].PutValue(DateTime.Now);

                // Add a second worksheet that will be hidden
                int hiddenIndex = workbook.Worksheets.Add();
                Worksheet hiddenSheet = workbook.Worksheets[hiddenIndex];
                hiddenSheet.Name = "HiddenSheet";
                hiddenSheet.Cells["A1"].PutValue("This content should NOT appear in HTML.");
                hiddenSheet.Cells["B2"].PutValue(12345);

                // Hide the second worksheet
                hiddenSheet.IsVisible = false;

                // ------------------------------------------------------------
                // 2. Configure HTML save options
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Do NOT export hidden worksheets
                    ExportHiddenWorksheet = false,
                    // Optional: make the output more readable
                    ExportGridLines = true,
                    ExportHeadings = true
                };

                // ------------------------------------------------------------
                // 3. Save the workbook to HTML
                // ------------------------------------------------------------
                workbook.Save(htmlOutputPath, htmlOptions);
                Console.WriteLine($"Workbook saved to HTML at: {Path.GetFullPath(htmlOutputPath)}");

                // ------------------------------------------------------------
                // 4. Verify that the hidden sheet is omitted
                // ------------------------------------------------------------
                if (File.Exists(htmlOutputPath))
                {
                    string htmlContent = File.ReadAllText(htmlOutputPath);

                    bool containsHiddenSheetName = htmlContent.Contains("HiddenSheet", StringComparison.OrdinalIgnoreCase);
                    bool containsHiddenSheetData = htmlContent.Contains("This content should NOT appear in HTML", StringComparison.OrdinalIgnoreCase);

                    if (!containsHiddenSheetName && !containsHiddenSheetData)
                    {
                        Console.WriteLine("Verification succeeded: Hidden worksheet was omitted from the HTML output.");
                    }
                    else
                    {
                        Console.WriteLine("Verification failed: Hidden worksheet data was found in the HTML output.");
                        if (containsHiddenSheetName)
                            Console.WriteLine("- Hidden sheet name detected.");
                        if (containsHiddenSheetData)
                            Console.WriteLine("- Hidden sheet cell data detected.");
                    }
                }
                else
                {
                    Console.WriteLine($"Error: HTML file '{htmlOutputPath}' was not created.");
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
