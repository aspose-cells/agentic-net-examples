// Title: How to verify that cell comments are copied when using Cells.CopyRow in Aspose.Cells for .NET
// Common Searches: Aspose.Cells copy row with comments C# example | validate comment preservation after Cells.CopyRow in .NET | check if cell notes are transferred when copying rows using Aspose.Cells | C# code to ensure comments move with copied rows in Aspose.Cells | how to test comment copying in an Aspose.Cells workbook
// Tags: Cells.CopyRow comment preservation | copy row with cell notes Aspose.Cells | comment transfer validation .NET | Aspose.Cells row copy verification | C# workbook comment duplication check

using System;
using System.IO;
using Aspose.Cells;

namespace CommentCopyValidation
{
    // The sample creates a workbook, adds comments to cells A1 and C1 in the first row, copies that row to a sixth row using Cells.CopyRow, then validates that the comments on the destination cells match the originals, outputs the result, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Define source and destination row indices (zero‑based)
                int sourceRow = 0;      // Row 1
                int destinationRow = 5; // Row 6

                // Add a comment to cell A1 (column 0)
                int commentIdxA = worksheet.Comments.Add("A1");
                Comment sourceComment = worksheet.Comments[commentIdxA];
                sourceComment.Author = "Author";
                sourceComment.Note = "Original row comment";

                // Add a second comment to cell C1 (column 2)
                int commentIdxC = worksheet.Comments.Add("C1");
                Comment secondComment = worksheet.Comments[commentIdxC];
                secondComment.Author = "Author";
                secondComment.Note = "Second comment in source row";

                // Copy the entire source row to the destination row
                // Use the overload that requires the source Cells collection
                cells.CopyRow(cells, sourceRow, destinationRow);

                // Validate that the comments have been transferred
                bool allCommentsCopied = true;

                // Check first comment (column A)
                Comment copiedCommentA = cells[destinationRow, 0].Comment;
                if (copiedCommentA == null || copiedCommentA.Note != sourceComment.Note)
                {
                    allCommentsCopied = false;
                    Console.WriteLine("Failed to copy comment from column A.");
                }

                // Check second comment (column C)
                Comment copiedCommentC = cells[destinationRow, 2].Comment;
                if (copiedCommentC == null || copiedCommentC.Note != secondComment.Note)
                {
                    allCommentsCopied = false;
                    Console.WriteLine("Failed to copy comment from column C.");
                }

                // Output validation result
                if (allCommentsCopied)
                {
                    Console.WriteLine("All comments were successfully copied to the destination row.");
                }
                else
                {
                    Console.WriteLine("One or more comments were not copied correctly.");
                }

                // Save the workbook for manual inspection (optional)
                string outputPath = "CommentCopyValidation.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
