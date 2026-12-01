// Title: Copy threaded comments from cell E5 to cell F6 while preserving author and timestamp using Aspose.Cells for .NET
// Common Searches: Aspose.Cells copy threaded comment from one cell to another C# | how to preserve author information when moving Excel threaded comments with Aspose.Cells | duplicate Excel threaded comment thread programmatically in .NET | copy threaded comment notes and timestamps using Aspose.Cells API | move comment thread from E5 to F6 in a workbook with Aspose.Cells
// Tags: Aspose.Cells duplicate threaded comment thread | retain comment author metadata Aspose.Cells | clone Excel threaded comment with timestamps | add comment container to target cell Aspose.Cells | programmatic threaded comment duplication .NET

using System;
using System.IO;
using Aspose.Cells;

// The example loads or creates an Excel workbook, adds a regular comment with threaded replies to cell E5, then creates a comment container in cell F6. It iterates through each threaded comment in the source, adds a new threaded comment to the target using the same author object, and copies the original creation time, finally saving the workbook with the duplicated threaded comments.
class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        Workbook workbook = null;

        try
        {
            // Load existing workbook if it exists; otherwise create a new one with sample data.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];

                // Add a regular comment to cell E5 (required before adding threaded comments).
                int srcCommentIdx = ws.Comments.Add("E5");
                Comment srcComment = ws.Comments[srcCommentIdx];
                srcComment.Note = "Parent comment for E5";

                // Add authors.
                ThreadedCommentAuthorCollection authors = workbook.Worksheets.ThreadedCommentAuthors;
                int authorAId = authors.Add("Alice", "alice@example.com", "A1");
                int authorBId = authors.Add("Bob", "bob@example.com", "B1");
                ThreadedCommentAuthor authorA = authors[authorAId];
                ThreadedCommentAuthor authorB = authors[authorBId];

                // First threaded comment.
                int tcIdx1 = srcComment.ThreadedComments.Add("First threaded comment", authorA);
                ThreadedComment tc1 = srcComment.ThreadedComments[tcIdx1];
                tc1.CreatedTime = DateTime.Now.AddMinutes(-10);

                // Reply threaded comment.
                int tcIdx2 = srcComment.ThreadedComments.Add("Reply from Bob", authorB);
                ThreadedComment tc2 = srcComment.ThreadedComments[tcIdx2];
                tc2.CreatedTime = DateTime.Now.AddMinutes(-5);

                // Save the initial workbook for later runs.
                workbook.Save(inputPath);
            }

            Worksheet worksheet = workbook.Worksheets[0];

            // Locate the source comment for cell E5.
            Comment sourceComment = null;
            try
            {
                // Preferred: direct indexer by cell name (available in recent versions).
                sourceComment = worksheet.Comments["E5"];
            }
            catch
            {
                // Fallback: iterate and match row/column.
                Cell e5 = worksheet.Cells["E5"];
                foreach (Comment c in worksheet.Comments)
                {
                    if (c.Row == e5.Row && c.Column == e5.Column)
                    {
                        sourceComment = c;
                        break;
                    }
                }
            }

            if (sourceComment == null)
            {
                Console.WriteLine("Source comment in cell E5 was not found. Exiting.");
                return;
            }

            // Ensure the target cell F6 has a comment container.
            int targetCommentIdx = worksheet.Comments.Add("F6");
            Comment targetComment = worksheet.Comments[targetCommentIdx];
            targetComment.Note = "Parent comment for F6 (auto‑generated)";

            // Copy each threaded comment from source to target.
            foreach (ThreadedComment srcThreaded in sourceComment.ThreadedComments)
            {
                int newIdx = targetComment.ThreadedComments.Add(srcThreaded.Notes, srcThreaded.Author);
                ThreadedComment newThreaded = targetComment.ThreadedComments[newIdx];
                newThreaded.CreatedTime = srcThreaded.CreatedTime;
            }

            // Save the workbook with the copied threaded comment.
            workbook.Save(outputPath);
            Console.WriteLine($"Threaded comment copied from E5 to F6 and saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
