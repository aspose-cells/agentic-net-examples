// Title: Create an Excel workbook, add threaded comments with multiple authors to specific cells, and save it as XLSX using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add threaded comment to a cell with author | how to set multiple threaded comment authors in Aspose.Cells workbook | save Excel file with threaded comments using Aspose.Cells .NET | example of adding replies to Excel threaded comments in C# | Aspose.Cells create workbook and insert threaded notes programmatically
// Tags: Aspose.Cells threaded comments API | add threaded comment to Excel cell C# | multiple comment authors Aspose.Cells | save workbook with comments Xlsx Aspose | programmatic Excel threaded notes .NET

using System;
using Aspose.Cells;

// The sample creates a new Workbook, registers two threaded comment authors, and uses a helper method to place regular comments followed by threaded comments (including replies) on cells A1, B2, and C3. Each threaded comment records the author, text, and creation time. Finally, the workbook is saved as "ThreadedCommentsDemo.xlsx" in XLSX format.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add threaded comment authors to the workbook
            int authorId1 = workbook.Worksheets.ThreadedCommentAuthors.Add("Alice", "alice@example.com", "A1");
            int authorId2 = workbook.Worksheets.ThreadedCommentAuthors.Add("Bob", "bob@example.com", "B1");

            ThreadedCommentAuthor author1 = workbook.Worksheets.ThreadedCommentAuthors[authorId1];
            ThreadedCommentAuthor author2 = workbook.Worksheets.ThreadedCommentAuthors[authorId2];

            // Helper method to add a threaded comment to a specific cell
            void AddThreadedComment(string cellName, string commentText, ThreadedCommentAuthor author)
            {
                // Ensure the cell exists (optional, but makes the example clearer)
                worksheet.Cells[cellName].PutValue($"Cell {cellName}");

                // Add a regular comment placeholder (required before adding threaded comments)
                int commentIndex = worksheet.Comments.Add(cellName);
                Comment comment = worksheet.Comments[commentIndex];

                // Add the threaded comment to the comment
                int threadedIndex = comment.ThreadedComments.Add(commentText, author);
                ThreadedComment threadedComment = comment.ThreadedComments[threadedIndex];

                // Optionally set additional properties
                threadedComment.CreatedTime = DateTime.Now;
                threadedComment.Notes = commentText;
            }

            // Add threaded comments to multiple cells
            AddThreadedComment("A1", "Initial comment from Alice", author1);
            AddThreadedComment("A1", "Reply from Bob", author2);

            AddThreadedComment("B2", "Bob's observation", author2);
            AddThreadedComment("B2", "Alice adds clarification", author1);

            AddThreadedComment("C3", "First note by Alice", author1);
            AddThreadedComment("C3", "Second note by Alice", author1);
            AddThreadedComment("C3", "Bob responds", author2);

            // Save the workbook in XLSX format
            string outputPath = "ThreadedCommentsDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
