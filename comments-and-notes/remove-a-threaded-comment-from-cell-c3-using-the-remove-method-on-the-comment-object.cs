// Title: Remove a threaded comment from cell C3 in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# code to delete a threaded comment in an Excel file using Aspose.Cells | Aspose.Cells remove comment from specific cell C3 | How to use worksheet.Comments.RemoveAt to delete comments in Aspose.Cells | Delete parent comment and its threaded replies with Aspose.Cells .NET | Remove threaded comment author and comment from workbook using Aspose.Cells
// Tags: Aspose.Cells worksheet.Comments.RemoveAt | delete threaded comment Aspose.Cells C# | remove Excel comment programmatically Aspose | C# Aspose.Cells comment removal example | threaded comment deletion Aspose.Cells workbook

using System;
using Aspose.Cells;

namespace RemoveThreadedCommentDemo
{
    // The example creates a new workbook, adds a regular comment and a threaded comment to cell C3, then removes the parent comment (which also deletes its threaded comments) using worksheet.Comments.RemoveAt, saves the file as RemovedThreadedComment.xlsx, and verifies that the comment no longer exists.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path where the workbook will be saved
                string outputPath = "RemovedThreadedComment.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // STEP 1: Add a regular comment to cell C3 and then add a threaded comment
                // ------------------------------------------------------------
                // Add a comment to cell C3 (row index 2, column index 2)
                int commentIndex = worksheet.Comments.Add(2, 2);
                Comment comment = worksheet.Comments[commentIndex];
                comment.Note = "Parent comment";

                // Ensure there is at least one threaded comment author
                ThreadedCommentAuthorCollection authors = workbook.Worksheets.ThreadedCommentAuthors;
                int authorId = authors.Add("Demo Author", "demo_user", "demo_provider");
                ThreadedCommentAuthor author = authors[authorId];

                // Add a threaded comment to the comment we just created
                int threadedCommentIndex = comment.ThreadedComments.Add("This is a threaded comment to be removed", author);
                ThreadedComment threadedComment = comment.ThreadedComments[threadedCommentIndex];

                Console.WriteLine($"Added threaded comment at index {threadedCommentIndex} with text: \"{threadedComment.Notes}\"");

                // ------------------------------------------------------------
                // STEP 2: Remove the threaded comment from cell C3
                // ------------------------------------------------------------
                // Removing the parent comment also removes all its threaded comments
                worksheet.Comments.RemoveAt(commentIndex);
                Console.WriteLine("Comment (and its threaded comments) removed from cell C3.");

                // ------------------------------------------------------------
                // STEP 3: Save the workbook to verify the removal
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\". Open it to confirm that cell C3 no longer contains a comment.");

                // Optional: Verify removal programmatically
                bool commentExists = false;
                foreach (Comment c in worksheet.Comments)
                {
                    if (c.Row == 2 && c.Column == 2)
                    {
                        commentExists = true;
                        break;
                    }
                }

                Console.WriteLine(commentExists
                    ? "Verification failed: comment still exists."
                    : "Verification succeeded: comment successfully removed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
