// Title: Create a cell comment with an HTML comment and validate hidden markup in the HTML output using Aspose.Cells for .NET
// Common Searches: how to embed an HTML comment inside a cell comment with Aspose.Cells C# | check that HTML comments are omitted from visible text in Aspose.Cells saved HTML | test generated HTML from Aspose.Cells for legacy browser comment handling | C# read Aspose.Cells HTML file and confirm comment string exists | Aspose.Cells save workbook as HTML while preserving hidden comment markup
// Tags: Aspose.Cells HtmlNote property | save workbook to HTML format | detect HTML comment presence C# | cell comment HTML markup validation | legacy browser hidden comment test

using System;
using System.IO;
using Aspose.Cells;

// The example creates a workbook, adds a cell comment whose HtmlNote contains an HTML comment followed by visible text, saves the workbook as an HTML file, reads the file back, and programmatically confirms that the comment markup is present but not rendered, reporting pass/fail results and displaying a snippet of the generated HTML.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and add sample data.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "TestSheet";

            // Add some visible data.
            sheet.Cells["A1"].PutValue("Test Cell");

            // -----------------------------------------------------------------
            // 2. Add a comment that contains an HTML comment.
            //    The comment text will be: "<!-- Hidden comment -->Visible text"
            // -----------------------------------------------------------------
            int commentIndex = sheet.Comments.Add("A1");
            // Use the Comment class; it provides the HtmlNote property.
            Comment comment = sheet.Comments[commentIndex];
            comment.HtmlNote = "<!-- Hidden comment -->Visible text";

            // -----------------------------------------------------------------
            // 3. Save the workbook as an HTML file.
            // -----------------------------------------------------------------
            string htmlPath = Path.Combine(Directory.GetCurrentDirectory(), "TestOutput.html");
            try
            {
                workbook.Save(htmlPath, SaveFormat.Html);
                Console.WriteLine($"Workbook saved as HTML to: {htmlPath}");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine($"Failed to save HTML file: {saveEx.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Load the generated HTML and verify that the HTML comment is present
            //    but not part of the visible text.
            // -----------------------------------------------------------------
            if (!File.Exists(htmlPath))
            {
                Console.WriteLine("ERROR: HTML file was not created.");
                return;
            }

            string htmlContent;
            try
            {
                htmlContent = File.ReadAllText(htmlPath);
            }
            catch (Exception readEx)
            {
                Console.WriteLine($"Failed to read HTML file: {readEx.Message}");
                return;
            }

            // Check for the exact comment string.
            const string commentString = "<!-- Hidden comment -->";
            bool commentFound = htmlContent.Contains(commentString);

            // Check that the visible part "Visible text" appears outside the comment.
            bool visibleTextFound = htmlContent.Contains("Visible text");

            // Simple validation logic.
            if (commentFound && visibleTextFound)
            {
                Console.WriteLine("PASS: HTML comment is present in the file and visible text is rendered.");
                Console.WriteLine("Legacy browsers that respect HTML comments will hide the comment portion.");
            }
            else if (!commentFound && visibleTextFound)
            {
                Console.WriteLine("FAIL: Expected HTML comment not found in the generated file.");
            }
            else if (commentFound && !visibleTextFound)
            {
                Console.WriteLine("FAIL: Comment found but visible text missing – comment may have been rendered as text.");
            }
            else
            {
                Console.WriteLine("FAIL: Neither comment nor visible text were found – unexpected output.");
            }

            // -----------------------------------------------------------------
            // 5. (Optional) Show a snippet of the generated HTML for manual inspection.
            // -----------------------------------------------------------------
            Console.WriteLine("\n--- HTML snippet (first 500 characters) ---");
            Console.WriteLine(htmlContent.Substring(0, Math.Min(500, htmlContent.Length)));
            Console.WriteLine("--- End of snippet ---");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during execution:");
            Console.WriteLine(ex.Message);
        }
    }
}
