// Title: C# example to confirm that Aspose.Cells HTML export includes comment tags (<!--) for cell comments
// Common Searches: how to verify that Aspose.Cells HTML export contains <!-- comment delimiters in C# | C# code to check for cell comment tags after saving workbook as HTML with Aspose.Cells | using HtmlSaveOptions in Aspose.Cells to ensure comments are written to the generated HTML | read generated HTML file in .NET and search for <!-- markers from Aspose.Cells export | validate visible comment export to HTML using Aspose.Cells and C#
// Tags: Aspose.Cells HTML export with cell comments | HtmlSaveOptions include comments C# | C# verify comment delimiters in generated HTML | read and search HTML file content .NET | validate Aspose.Cells comment tag presence | export workbook to HTML comment validation

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCommentExportValidation
{
    // The sample creates a workbook, adds a visible comment to cell A1, saves it as HTML using HtmlSaveOptions, reads the resulting HTML file, and checks for the "<!--" sequence to confirm that comment tags are exported.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated HTML file
            string htmlOutputPath = "CommentExportTest.html";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add a visible comment to cell A1
                int commentIndex = worksheet.Comments.Add("A1");
                Comment comment = worksheet.Comments[commentIndex];
                comment.Note = "This is a test comment for HTML export.";
                comment.IsVisible = true;

                // 3. Configure HTML save options (comments are exported by default)
                HtmlSaveOptions htmlSaveOptions = new HtmlSaveOptions();

                // 4. Save the workbook as HTML
                workbook.Save(htmlOutputPath, htmlSaveOptions);
                Console.WriteLine($"Workbook saved to HTML at: {Path.GetFullPath(htmlOutputPath)}");

                // 5. Read the generated HTML file (ensure it exists)
                if (File.Exists(htmlOutputPath))
                {
                    string htmlContent = File.ReadAllText(htmlOutputPath);

                    // 6. Validate that the HTML contains comment tags ("<!--")
                    bool containsCommentTag = htmlContent.Contains("<!--");

                    if (containsCommentTag)
                    {
                        Console.WriteLine("Validation succeeded: HTML contains comment tags (\"<!--\").");
                    }
                    else
                    {
                        Console.WriteLine("Validation failed: HTML does NOT contain comment tags (\"<!--\").");
                    }
                }
                else
                {
                    Console.WriteLine($"Error: HTML file not found at {Path.GetFullPath(htmlOutputPath)}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Optional cleanup: delete the generated HTML file if not needed after validation
                // Uncomment the following lines to enable cleanup.
                // if (File.Exists(htmlOutputPath))
                // {
                //     File.Delete(htmlOutputPath);
                // }
            }
        }
    }
}
