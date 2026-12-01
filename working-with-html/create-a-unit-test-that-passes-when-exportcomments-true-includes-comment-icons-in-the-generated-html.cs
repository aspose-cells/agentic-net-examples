// Title: C# unit test to verify that HtmlSaveOptions.IsExportComments adds comment icons when exporting a workbook to HTML with Aspose.Cells
// Common Searches: how to write a C# unit test for Aspose.Cells HtmlSaveOptions IsExportComments | verify comment icons are included in HTML output using Aspose.Cells | Aspose.Cells export comments to HTML unit test example C# | check for comment icon markup in Aspose.Cells generated HTML | C# test for Aspose.Cells HTML export comment visibility
// Tags: Aspose.Cells HtmlSaveOptions export comments | C# unit testing Aspose.Cells HTML export | verify comment icon presence in exported HTML | Aspose.Cells workbook to HTML with comment icons | detect comment markup in Aspose.Cells HTML output

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsExportCommentsTest
{
    // The example creates a temporary workbook, adds a comment with HTML content to cell A1, enables HtmlSaveOptions.IsExportComments, saves the workbook as HTML, reads the generated file, and checks for typical comment icon markers such as the word "comment", a CSS class "comment", or the identifier "aspnet-comment". The test returns true when any marker is found and cleans up temporary files afterward.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                bool result = TestExportCommentsIncludesIcons();
                Console.WriteLine(result
                    ? "TEST PASSED: Comment icons are present in the exported HTML."
                    : "TEST FAILED: Comment icons were NOT found in the exported HTML.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("TEST ERROR: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>True if the comment icon is detected; otherwise false.</returns>
        static bool TestExportCommentsIncludesIcons()
        {
            // Prepare temporary folder and file names
            string tempFolder = Path.Combine(Path.GetTempPath(), "AsposeCellsExportCommentsTest");
            Directory.CreateDirectory(tempFolder);
            string htmlFilePath = Path.Combine(tempFolder, "ExportedWithComments.html");

            try
            {
                // 1. Create a workbook and add a comment to cell A1
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleSheet";

                // Put some visible data
                sheet.Cells["A1"].PutValue("Cell with comment");

                // Add a comment to A1
                int commentIndex = sheet.Comments.Add("A1");
                sheet.Comments[commentIndex].Note = "This is a test comment.";
                // Ensure an HTML note is set (helps generate an icon)
                sheet.Comments[commentIndex].HtmlNote = "<b>HTML formatted comment</b>";

                // 2. Configure HTML save options to export comments
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
                htmlOptions.IsExportComments = true;          // property under test
                htmlOptions.ExportGridLines = true;           // make output easier to read
                htmlOptions.ExportHeadings = true;            // optional
                htmlOptions.ExportActiveWorksheetOnly = true; // only the first sheet

                // 3. Export the workbook to HTML
                workbook.Save(htmlFilePath, htmlOptions);

                // 4. Verify that the generated HTML contains a comment icon.
                if (!File.Exists(htmlFilePath))
                    throw new FileNotFoundException("HTML file was not created.", htmlFilePath);

                string htmlContent = File.ReadAllText(htmlFilePath);

                // Look for typical markers of a comment icon.
                bool containsCommentImg = htmlContent.IndexOf("comment", StringComparison.OrdinalIgnoreCase) >= 0;
                bool containsCommentDiv = htmlContent.IndexOf("class=\"comment\"", StringComparison.OrdinalIgnoreCase) >= 0;
                bool containsCommentClass = htmlContent.IndexOf("aspnet-comment", StringComparison.OrdinalIgnoreCase) >= 0;

                // Return true if any of the expected markers were found
                return containsCommentImg || containsCommentDiv || containsCommentClass;
            }
            finally
            {
                // Clean up temporary files (optional – comment out if you need to inspect the output)
                try
                {
                    if (File.Exists(htmlFilePath))
                        File.Delete(htmlFilePath);
                    if (Directory.Exists(tempFolder))
                        Directory.Delete(tempFolder);
                }
                catch
                {
                    // Ignored – cleanup failure should not affect test result
                }
            }
        }
    }
}
