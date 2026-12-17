// Title: How to include hidden worksheets when saving an Excel workbook to HTML with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# save workbook to HTML with hidden sheets included | HtmlSaveOptions ExportHiddenWorksheet true example in .NET | Export hidden worksheet to HTML using Aspose.Cells API | C# generate HTML from Excel that contains hidden worksheets | Verify hidden worksheet content in HTML output with Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions ExportHiddenWorksheet | C# hidden worksheet HTML export | Excel hidden sheet inclusion in HTML via Aspose | Aspose.Cells HTML conversion hidden worksheets | ExportHiddenWorksheet property usage

using System;
using System.IO;
using Aspose.Cells;

namespace ExportHiddenWorksheetDemo
{
    // The example creates a workbook with a visible and a hidden worksheet, sets HtmlSaveOptions.ExportHiddenWorksheet to true, saves the workbook as an HTML file, and verifies that the hidden sheet's name or content appears in the generated HTML.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook with two worksheets.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // First (visible) worksheet
                Worksheet visibleSheet = workbook.Worksheets[0];
                visibleSheet.Name = "VisibleSheet";
                visibleSheet.Cells["A1"].PutValue("This is a visible sheet.");

                // Second worksheet – will be hidden
                Worksheet hiddenSheet = workbook.Worksheets.Add("HiddenSheet");
                hiddenSheet.Cells["A1"].PutValue("This is a hidden sheet.");
                hiddenSheet.IsVisible = false; // Hide the worksheet

                // -----------------------------------------------------------------
                // 2. Configure HTML save options.
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportHiddenWorksheet = true,          // Include hidden sheets
                    ExportActiveWorksheetOnly = false      // Export the whole workbook
                };

                // Define output file path.
                string outputPath = Path.Combine(Environment.CurrentDirectory, "WorkbookWithHiddenSheet.html");

                // Ensure the directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // -----------------------------------------------------------------
                // 3. Save the workbook to HTML using the configured options.
                // -----------------------------------------------------------------
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"HTML file saved to: {outputPath}");

                // -----------------------------------------------------------------
                // 4. Verify that the hidden worksheet content is present in the HTML.
                // -----------------------------------------------------------------
                if (File.Exists(outputPath))
                {
                    string htmlContent = File.ReadAllText(outputPath);
                    bool hiddenSheetFound = htmlContent.Contains("HiddenSheet") ||
                                            htmlContent.Contains("This is a hidden sheet.");

                    Console.WriteLine(hiddenSheetFound
                        ? "Verification succeeded: Hidden worksheet content is present in the HTML."
                        : "Verification failed: Hidden worksheet content is NOT present in the HTML.");
                }
                else
                {
                    Console.WriteLine("Verification failed: HTML file was not created.");
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
