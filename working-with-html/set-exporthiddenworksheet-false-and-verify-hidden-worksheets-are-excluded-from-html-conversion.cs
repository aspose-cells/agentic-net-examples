// Title: How to exclude hidden worksheets from HTML export using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# hide worksheet from HTML output using HtmlSaveOptions | set ExportHiddenWorksheet false to skip hidden sheets when saving as HTML | verify hidden worksheet not included in generated HTML file Aspose.Cells | C# code sample for exporting only visible worksheets to HTML with Aspose.Cells | Aspose.Cells HTML conversion exclude hidden worksheets example
// Tags: HtmlSaveOptions ExportHiddenWorksheet false | Aspose.Cells hide worksheet during HTML export | C# export visible worksheets to HTML | verify hidden sheet exclusion in HTML output | Aspose.Cells HTML save options configuration

using System;
using System.IO;
using Aspose.Cells;

namespace ExportHiddenWorksheetDemo
{
    // The example creates a workbook with one visible and one hidden worksheet, sets HtmlSaveOptions.ExportHiddenWorksheet to false, saves the workbook as HTML, and then reads the HTML file to confirm that only the visible sheet's content appears while the hidden sheet's content is omitted.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file names (saved in the current working directory)
            string workbookPath = Path.Combine(Directory.GetCurrentDirectory(), "DemoWorkbook.xlsx");
            string htmlPath = Path.Combine(Directory.GetCurrentDirectory(), "DemoWorkbook.html");

            try
            {
                // -------------------------------------------------
                // 1. Create a workbook with two worksheets
                // -------------------------------------------------
                Workbook workbook = new Workbook();

                // Worksheet 0 – visible
                Worksheet visibleSheet = workbook.Worksheets[0];
                visibleSheet.Name = "VisibleSheet";
                visibleSheet.Cells["A1"].PutValue("This is the visible sheet.");

                // Worksheet 1 – hidden
                int hiddenIndex = workbook.Worksheets.Add();
                Worksheet hiddenSheet = workbook.Worksheets[hiddenIndex];
                hiddenSheet.Name = "HiddenSheet";
                hiddenSheet.Cells["A1"].PutValue("This is the hidden sheet.");
                hiddenSheet.IsVisible = false; // Hide the worksheet

                // Save the workbook (optional, just to have a physical .xlsx)
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{workbookPath}'.");

                // -------------------------------------------------
                // 2. Configure HTML save options – exclude hidden worksheets
                // -------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportHiddenWorksheet = false, // Do NOT export hidden worksheets
                    ExportGridLines = true,
                    ExportHeadings = true,
                    PageTitle = "ExportHiddenWorksheet Demo"
                };

                // -------------------------------------------------
                // 3. Save the workbook as HTML using the options
                // -------------------------------------------------
                workbook.Save(htmlPath, htmlOptions);
                Console.WriteLine($"HTML file saved to '{htmlPath}' with ExportHiddenWorksheet = false.");

                // -------------------------------------------------
                // 4. Verify that the hidden worksheet content is NOT present in the HTML
                // -------------------------------------------------
                if (File.Exists(htmlPath))
                {
                    string htmlContent = File.ReadAllText(htmlPath);

                    bool containsVisible = htmlContent.Contains("This is the visible sheet.");
                    bool containsHidden = htmlContent.Contains("This is the hidden sheet.");

                    Console.WriteLine();
                    Console.WriteLine("Verification Results:");
                    Console.WriteLine($"- Visible sheet content found: {(containsVisible ? "YES" : "NO")}");
                    Console.WriteLine($"- Hidden sheet content found: {(containsHidden ? "YES (ERROR)" : "NO (EXPECTED)")}");

                    if (containsVisible && !containsHidden)
                    {
                        Console.WriteLine("SUCCESS: Hidden worksheet was correctly excluded from the HTML output.");
                    }
                    else
                    {
                        Console.WriteLine("FAILURE: Hidden worksheet handling did not work as expected.");
                    }
                }
                else
                {
                    Console.WriteLine($"ERROR: HTML file '{htmlPath}' was not found.");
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
