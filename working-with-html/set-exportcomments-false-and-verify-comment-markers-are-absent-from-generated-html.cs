using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Paths for the workbook and the generated HTML file
        const string htmlOutputPath = "ExportCommentsDemo.html";

        try
        {
            // ------------------------------------------------------------
            // 1. Create a workbook and add a comment to a cell (A1)
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Add a comment to cell A1
            int commentIndex = sheet.Comments.Add("A1");
            Comment comment = sheet.Comments[commentIndex];
            const string commentText = "This is a test comment.";
            comment.Note = commentText;

            // ------------------------------------------------------------
            // 2. Configure HTML save options: disable comment export
            // ------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Explicitly turn off comment export
                IsExportComments = false
            };

            // ------------------------------------------------------------
            // 3. Save the workbook as HTML using the configured options
            // ------------------------------------------------------------
            workbook.Save(htmlOutputPath, htmlOptions);
            Console.WriteLine($"Workbook saved to HTML at '{Path.GetFullPath(htmlOutputPath)}'.");

            // ------------------------------------------------------------
            // 4. Verify that the comment text does NOT appear in the HTML
            // ------------------------------------------------------------
            if (!File.Exists(htmlOutputPath))
            {
                Console.WriteLine("ERROR: HTML file was not created.");
                return;
            }

            string htmlContent;
            try
            {
                htmlContent = File.ReadAllText(htmlOutputPath);
            }
            catch (Exception readEx)
            {
                Console.WriteLine("Failed to read the generated HTML file:");
                Console.WriteLine(readEx.Message);
                return;
            }

            bool commentFound = htmlContent.Contains(commentText, StringComparison.Ordinal);
            if (commentFound)
            {
                Console.WriteLine("FAILURE: Comment text was found in the generated HTML.");
            }
            else
            {
                Console.WriteLine("SUCCESS: Comment text is absent from the generated HTML as expected.");
            }

            // Additional sanity check: look for typical comment marker strings
            // (Aspose often uses the class name "comment" in the HTML)
            bool markerFound = htmlContent.Contains("class=\"comment\"", StringComparison.OrdinalIgnoreCase) ||
                               htmlContent.Contains("class='comment'", StringComparison.OrdinalIgnoreCase);
            if (markerFound)
            {
                Console.WriteLine("WARNING: HTML contains a generic comment marker even though comments were disabled.");
            }
            else
            {
                Console.WriteLine("No generic comment markers detected in the HTML.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
        }
    }
}