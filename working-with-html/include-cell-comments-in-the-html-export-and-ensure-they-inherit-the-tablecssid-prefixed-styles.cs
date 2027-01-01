// Title: Export Excel to HTML with cell comments and TableCssId‑prefixed CSS using Aspose.Cells for .NET
// Common Searches: c# aspnet export excel workbook to html including cell comments aspose.cells | how to set TableCssId prefix for html tables when saving Excel as html with Aspose.Cells | include rich HtmlNote comments in html output using Aspose.Cells HtmlSaveOptions | save excel file as html with presentation preference and custom css class prefix c# | asp.net core generate html from excel preserving comments and custom table styles
// Tags: Aspose.Cells HtmlSaveOptions export comments | TableCssId CSS class prefix Aspose.Cells | Excel to HTML conversion with cell comments C# | rich HTML comment formatting Aspose.Cells | presentation preference html export Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample program checks for an existing Excel file, creates one with a comment if missing, loads the workbook, ensures at least one comment, configures HtmlSaveOptions with a TableCssId prefix ("MyTable") and PresentationPreference, then saves the workbook as HTML. The resulting HTML includes cell comments (both plain text and HtmlNote content) and applies CSS classes that inherit the specified TableCssId prefix.
class Program
{
    static void Main()
    {
        // Path to the source Excel file (adjust as needed)
        string sourcePath = "SampleWithComments.xlsx";

        // Verify that the source file exists; if not, create a sample workbook with a comment
        if (!File.Exists(sourcePath))
        {
            Console.WriteLine($"Source file not found: {sourcePath}");
            Console.WriteLine("Creating a sample workbook with a comment for demonstration purposes.");

            try
            {
                // Create a new workbook and add a comment programmatically
                Workbook wbCreate = new Workbook();
                Worksheet wsCreate = wbCreate.Worksheets[0];
                wsCreate.Cells["B2"].PutValue("Cell with comment");

                // Add a comment to B2
                Comment comment = wsCreate.Comments[wsCreate.Comments.Add("B2")];
                comment.Note = "This is a **sample comment** added via Aspose.Cells.";
                // Use HtmlNote to provide rich HTML content (optional)
                comment.HtmlNote = "<b>This is a sample comment</b><br/>It supports <i>HTML</i> formatting.";

                // Save the temporary workbook so the rest of the code can work with a file
                wbCreate.Save(sourcePath);
                Console.WriteLine($"Sample workbook created at: {sourcePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while creating the sample workbook:");
                Console.WriteLine(ex.Message);
                return;
            }
        }

        // Load the workbook
        Workbook workbook;
        try
        {
            workbook = new Workbook(sourcePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error loading workbook:");
            Console.WriteLine(ex.Message);
            return;
        }

        Worksheet worksheet = workbook.Worksheets[0];

        // Ensure there is at least one comment; if not, add one for demo
        if (worksheet.Comments.Count == 0)
        {
            Comment demoComment = worksheet.Comments[worksheet.Comments.Add("A1")];
            demoComment.Note = "Demo comment added because the original file had none.";
            demoComment.HtmlNote = "<span style='color:green;'>Demo <u>HTML</u> comment.</span>";
        }

        // Prepare HTML save options
        HtmlSaveOptions saveOptions = new HtmlSaveOptions
        {
            // Prefix for generated table CSS classes
            TableCssId = "MyTable",

            // Make the HTML output more presentation‑oriented
            PresentationPreference = true
        };

        // Define output HTML file path
        string outputHtml = "ExportedWithComments.html";

        // Save the workbook as HTML with the configured options
        try
        {
            workbook.Save(outputHtml, saveOptions);
            Console.WriteLine($"Workbook successfully exported to HTML: {outputHtml}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error during HTML export:");
            Console.WriteLine(ex.Message);
        }

        // Inform the user about the generated CSS class definitions
        Console.WriteLine("The generated HTML uses the TableCssId prefix \"MyTable\".");
        Console.WriteLine("Comments are included in the HTML export.");
    }
}
