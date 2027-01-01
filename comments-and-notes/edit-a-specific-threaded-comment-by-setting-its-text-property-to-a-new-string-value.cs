// Title: How to edit the text of a specific threaded comment in an Excel workbook using Aspose.Cells for .NET
// Common Searches: how to change threaded comment text with Aspose.Cells in C# | Aspose.Cells example for editing a specific threaded comment in Excel | C# code to set Notes property of a ThreadedComment object | updating threaded comment content in an Excel workbook using Aspose.Cells | modify Excel comment thread programmatically with Aspose.Cells .NET
// Tags: update threaded comment notes Aspose.Cells | set ThreadedComment Notes property C# | modify Excel threaded comment text Aspose.Cells | Aspose.Cells threaded comment author usage | save workbook after editing threaded comment Aspose.Cells

using System;
using Aspose.Cells;

// The sample creates a workbook, adds a regular comment to cell A1, defines a threaded comment author, inserts a threaded comment, updates the ThreadedComment's Notes property with new text, and saves the workbook as EditedThreadedComment.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a regular comment to cell A1 (required to host threaded comments)
            int commentIndex = worksheet.Comments.Add("A1");
            Comment comment = worksheet.Comments[commentIndex];
            comment.Note = "Base comment for threaded discussion";

            // Add a threaded comment author to the workbook
            int authorIndex = workbook.Worksheets.ThreadedCommentAuthors.Add(
                "John Doe",               // Author name
                "john.doe@example.com",  // User ID / email
                "EXAMPLE_PROVIDER");     // Provider ID
            ThreadedCommentAuthor author = workbook.Worksheets.ThreadedCommentAuthors[authorIndex];

            // Add a threaded comment to the comment we just created
            int threadedCommentIndex = comment.ThreadedComments.Add(
                "Initial threaded comment text", // Original text
                author);                        // Author
            ThreadedComment threadedComment = comment.ThreadedComments[threadedCommentIndex];

            Console.WriteLine("Before edit: " + threadedComment.Notes);

            // ---- Task: Edit the specific threaded comment's text ----
            string newText = "Updated threaded comment text";
            threadedComment.Notes = newText; // Set the new string value

            Console.WriteLine("After edit: " + threadedComment.Notes);
            // ---------------------------------------------------------

            // Save the workbook to verify the change
            string outputPath = "EditedThreadedComment.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
