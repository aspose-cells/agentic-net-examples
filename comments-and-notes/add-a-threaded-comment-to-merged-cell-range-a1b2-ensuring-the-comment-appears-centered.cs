// Title: How to add a centered threaded comment to a merged range A1:B2 in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add threaded comment to merged cells A1:B2 centered | center threaded comment on merged range in Excel with Aspose.Cells .NET | create comment author and attach threaded comment to merged cells using Aspose.Cells | make threaded comment visible on merged cells in C# Aspose.Cells example | save workbook with threaded comments after merging cells using Aspose.Cells
// Tags: threaded comment on merged cells Aspose.Cells | centered comment placement merged range .NET | comment author creation Aspose.Cells C# | merge cells A1:B2 add comments Aspose.Cells | save Excel workbook with threaded comments Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ThreadedCommentOnMergedCell
{
    // The example creates a new workbook, merges cells A1:B2, defines a threaded comment author, adds a visible regular comment to the top‑left cell, attaches a centered threaded comment to that comment, and saves the file as ThreadedComment_MergedCell.xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output workbook
                string outputPath = "ThreadedComment_MergedCell.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Merge the range A1:B2
                // ------------------------------------------------------------
                worksheet.Cells.Merge(0, 0, 2, 2);
                worksheet.Cells["A1"].PutValue("Merged Cell A1:B2");

                // ------------------------------------------------------------
                // 2. Add a threaded comment author (required for threaded comments)
                // ------------------------------------------------------------
                int authorId = workbook.Worksheets.ThreadedCommentAuthors.Add(
                    "Demo Author",
                    "demo.author@example.com",
                    "DemoProvider");

                ThreadedCommentAuthor author = workbook.Worksheets.ThreadedCommentAuthors[authorId];

                // ------------------------------------------------------------
                // 3. Add a regular comment to the top‑left cell of the merged range (A1)
                // ------------------------------------------------------------
                int commentIndex = worksheet.Comments.Add("A1");
                Comment comment = worksheet.Comments[commentIndex];
                comment.Note = "Parent comment for threaded discussion";

                // Make the comment visible when the file is opened
                comment.IsVisible = true;

                // ------------------------------------------------------------
                // 4. Add a threaded comment to the comment we just created
                // ------------------------------------------------------------
                int threadedIndex = comment.ThreadedComments.Add(
                    "This is a threaded comment attached to a merged cell.",
                    author);

                ThreadedComment threadedComment = comment.ThreadedComments[threadedIndex];
                threadedComment.CreatedTime = DateTime.Now;
                threadedComment.Notes = "Threaded comment text (centered)";

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("A threaded comment has been added to the merged range A1:B2.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
