// Title: Create a C# unit test that verifies HtmlSaveOptions.ExportHiddenWorksheet adds hidden worksheet titles to the generated HTML using Aspose.Cells
// Common Searches: how to write a unit test for Aspose.Cells HtmlSaveOptions ExportHiddenWorksheet in C# | verify hidden worksheet name appears in HTML export with Aspose.Cells | C# Aspose.Cells export hidden sheets to HTML unit test example | unit testing Aspose.Cells HTML export includes hidden sheet titles | Aspose.Cells HtmlSaveOptions ExportHiddenWorksheet true unit test code
// Tags: Aspose.Cells HtmlSaveOptions ExportHiddenWorksheet | C# unit test Aspose.Cells HTML export | hidden worksheet title verification in HTML | memory stream HTML content validation Aspose.Cells | export hidden worksheets to HTML Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsExportHiddenWorksheetTest
{
    // The example creates a workbook with a visible and a hidden worksheet, sets HtmlSaveOptions.ExportHiddenWorksheet to true, saves the workbook to a MemoryStream as HTML, converts the stream to a UTF‑8 string, and asserts that both the hidden and visible sheet names are present in the HTML output, throwing an exception if either title is missing.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                ExportHiddenWorksheet_IncludesHiddenSheetTitle();
                Console.WriteLine("Test passed: Hidden worksheet title was found in the HTML output.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Test failed: {ex.Message}");
                Environment.Exit(1);
            }
        }

        static void ExportHiddenWorksheet_IncludesHiddenSheetTitle()
        {
            try
            {
                // 1. Create a new workbook with a visible and a hidden worksheet.
                Workbook workbook = new Workbook();
                Worksheet visibleSheet = workbook.Worksheets[0];
                visibleSheet.Name = "VisibleSheet";
                visibleSheet.Cells["A1"].PutValue("Visible content");

                Worksheet hiddenSheet = workbook.Worksheets.Add("HiddenSheet");
                hiddenSheet.IsVisible = false; // Hide the sheet.
                hiddenSheet.Cells["A1"].PutValue("Hidden content");

                // 2. Configure HtmlSaveOptions to export hidden worksheets.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportHiddenWorksheet = true,          // Include hidden sheets.
                    ExportActiveWorksheetOnly = false,    // Export the whole workbook.
                    Encoding = Encoding.UTF8               // Use UTF‑8 encoding.
                };

                // 3. Save the workbook to a memory stream as HTML.
                using (MemoryStream htmlStream = new MemoryStream())
                {
                    // Use the overload that accepts a stream and SaveOptions.
                    workbook.Save(htmlStream, htmlOptions);

                    // 4. Convert the stream to a string for verification.
                    string htmlContent = Encoding.UTF8.GetString(htmlStream.ToArray());

                    // 5. Verify that both sheet titles appear in the HTML.
                    if (!htmlContent.Contains("HiddenSheet"))
                        throw new InvalidOperationException(
                            "The generated HTML does not contain the hidden worksheet title 'HiddenSheet'.");

                    if (!htmlContent.Contains("VisibleSheet"))
                        throw new InvalidOperationException(
                            "The generated HTML does not contain the visible worksheet title 'VisibleSheet'.");

                    // Optional: write HTML to a file for manual inspection.
                    // File.WriteAllText("ExportedWorkbook.html", htmlContent, Encoding.UTF8);
                }
            }
            catch (Exception ex)
            {
                // Wrap any exception to provide context for the caller.
                throw new Exception("Error during ExportHiddenWorksheet test.", ex);
            }
        }
    }
}
