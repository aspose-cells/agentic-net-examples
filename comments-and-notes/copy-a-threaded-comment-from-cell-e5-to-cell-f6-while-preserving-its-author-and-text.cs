// Title: Copy threaded comments from cell E5 to cell F6 while preserving author and timestamp using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells copy threaded comment from one cell to another preserving author | How to move Excel threaded comments with original metadata using Aspose.Cells .NET | Aspose.Cells example for duplicating threaded comments between cells | Copy Excel comment thread E5 to F6 with author info in C# | Preserve created time when copying threaded comments in Aspose.Cells
// Tags: threaded comment migration Aspose.Cells | author metadata preservation Aspose.Cells | Excel threaded comment duplication C# | worksheet comment management API | comment created time transfer

using System;
using System.IO;
using Aspose.Cells;

namespace ThreadedCommentCopyDemo
{
    // The sample loads or creates an Excel workbook, finds the threaded comment attached to cell E5, creates (or reuses) a comment container at cell F6, and then copies each threaded comment's text, author, and creation time to the destination cell using Aspose.Cells for .NET before saving the result to output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a new one with a sample threaded comment
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a new workbook and add a sample threaded comment to E5 for demonstration purposes
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];

                // Ensure there is at least one threaded comment author
                int authorId = workbook.Worksheets.ThreadedCommentAuthors.Add("Demo Author", "demo@example.com", "DemoId");
                ThreadedCommentAuthor author = workbook.Worksheets.ThreadedCommentAuthors[authorId];

                // Add a regular comment (required container for threaded comments)
                int commentIdx = ws.Comments.Add("E5");
                Comment comment = ws.Comments[commentIdx];
                comment.Note = "Parent comment (optional)";

                // Add a threaded comment to E5
                ws.Comments.AddThreadedComment(4, 4, "Sample threaded comment text", author);
                Console.WriteLine("Created a new workbook with a sample threaded comment in cell E5.");
            }

            // Work with the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Locate the comment that belongs to cell E5 (row 4, column 4 – zero‑based indexes)
            Comment sourceComment = null;
            foreach (Comment c in worksheet.Comments)
            {
                if (c.Row == 4 && c.Column == 4)
                {
                    sourceComment = c;
                    break;
                }
            }

            if (sourceComment == null)
            {
                Console.WriteLine("No comment found at cell E5. Nothing to copy.");
                return;
            }

            // Ensure the source comment actually contains threaded comments
            if (sourceComment.ThreadedComments.Count == 0)
            {
                Console.WriteLine("The comment at E5 does not contain any threaded comments.");
                return;
            }

            // Destination cell coordinates (F6 => row 5, column 5)
            int destRow = 5;
            int destColumn = 5;

            // Optionally create a parent comment container at the destination cell
            // (If a comment already exists at F6, we reuse it; otherwise we add a new one.)
            Comment destComment = null;
            foreach (Comment c in worksheet.Comments)
            {
                if (c.Row == destRow && c.Column == destColumn)
                {
                    destComment = c;
                    break;
                }
            }

            if (destComment == null)
            {
                int destCommentIdx = worksheet.Comments.Add(destRow, destColumn);
                destComment = worksheet.Comments[destCommentIdx];
                destComment.Note = "Destination parent comment (optional)";
            }

            // Copy each threaded comment from source to destination, preserving author and text
            foreach (ThreadedComment srcThreaded in sourceComment.ThreadedComments)
            {
                // Add the threaded comment to the destination cell
                int newIdx = worksheet.Comments.AddThreadedComment(destRow, destColumn, srcThreaded.Notes, srcThreaded.Author);
                ThreadedComment copiedThreaded = worksheet.Comments[destComment.Row, destComment.Column].ThreadedComments[newIdx];

                // Preserve additional properties such as CreatedTime if needed
                copiedThreaded.CreatedTime = srcThreaded.CreatedTime;
                // Preserve any other custom properties here (e.g., Notes already copied)
            }

            // Save the workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Threaded comment(s) successfully copied from E5 to F6 and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
