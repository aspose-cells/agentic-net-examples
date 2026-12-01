// Title: Generate an XLSX file with threaded comments and replies from multiple authors using Aspose.Cells for .NET
// Common Searches: how to add threaded comments with multiple authors in Aspose.Cells C# | Aspose.Cells C# example for replying to a threaded comment in Excel | save Excel workbook with threaded comments as .xlsx using Aspose.Cells | add a threaded comment to cell A1 with Aspose.Cells .NET | create threaded comment authors and assign them to comments in Aspose.Cells
// Tags: add threaded comments Aspose.Cells .NET | multiple comment authors Excel Aspose.Cells | threaded comment reply Aspose.Cells | save workbook as XLSX with comments Aspose.Cells | initialize workbook and set cell values Aspose.Cells

using System;
using Aspose.Cells;

namespace ThreadedCommentsDemo
{
    // The sample creates a new Workbook, defines two threaded comment authors (Alice and Bob), adds threaded comments and replies to cells A1, B2, and C3, sets cell values for context, and saves the result as ThreadedCommentsDemo.xlsx in XLSX format using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Add two threaded comment authors
                int authorId1 = workbook.Worksheets.ThreadedCommentAuthors.Add("Alice", "alice@example.com", "A1");
                int authorId2 = workbook.Worksheets.ThreadedCommentAuthors.Add("Bob", "bob@example.com", "B1");

                ThreadedCommentAuthor authorAlice = workbook.Worksheets.ThreadedCommentAuthors[authorId1];
                ThreadedCommentAuthor authorBob = workbook.Worksheets.ThreadedCommentAuthors[authorId2];

                // Add threaded comments to multiple cells
                // Cell A1 (row 0, column 0)
                worksheet.Comments.AddThreadedComment(0, 0, "First comment by Alice", authorAlice);
                // Add a reply from Bob to the same cell
                worksheet.Comments.AddThreadedComment(0, 0, "Reply from Bob", authorBob);

                // Cell B2 (row 1, column 1)
                worksheet.Comments.AddThreadedComment(1, 1, "Bob's comment on B2", authorBob);

                // Cell C3 (row 2, column 2)
                worksheet.Comments.AddThreadedComment(2, 2, "Alice adds a note to C3", authorAlice);
                // Another comment on C3 by Bob
                worksheet.Comments.AddThreadedComment(2, 2, "Bob follows up on C3", authorBob);

                // Optionally, set some cell values so the comments are visible in context
                worksheet.Cells["A1"].PutValue("Item A1");
                worksheet.Cells["B2"].PutValue("Item B2");
                worksheet.Cells["C3"].PutValue("Item C3");

                // Save the workbook in XLSX format
                string outputPath = "ThreadedCommentsDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook with threaded comments:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
