// Title: How to add a centered threaded comment to a merged cell range A1:B2 with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add threaded comment to merged cells and center it | center comment shape inside merged range A1:B2 using Aspose.Cells | calculate merged cell dimensions for comment positioning Aspose.Cells .NET | set threaded comment author and position in merged cells Aspose.Cells | adjust comment shape size and offset for merged cells Aspose.Cells C#
// Tags: threaded comment merged cells Aspose.Cells | center comment box Aspose.Cells | comment box dimensions Aspose.Cells | merged range size Aspose.Cells | add comment author Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a workbook, merges cells A1:B2, adds a threaded comment with an author, sizes the comment shape, computes the merged range dimensions, offsets the shape to center it within the merged area, and saves the file as MergedCellThreadedComment.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Merge the range A1:B2 (rows 0-1, columns 0-1)
            // ------------------------------------------------------------
            worksheet.Cells.Merge(0, 0, 2, 2);
            worksheet.Cells["A1"].PutValue("Merged Area");

            // ------------------------------------------------------------
            // 2. Add a threaded comment author to the workbook
            // ------------------------------------------------------------
            int authorId = workbook.Worksheets.ThreadedCommentAuthors.Add(
                "John Doe", "john.doe@example.com", "JD");
            ThreadedCommentAuthor author = workbook.Worksheets.ThreadedCommentAuthors[authorId];

            // ------------------------------------------------------------
            // 3. Add a regular comment to the top‑left cell of the merged range (A1)
            // ------------------------------------------------------------
            int commentIdx = worksheet.Comments.Add("A1");
            Comment comment = worksheet.Comments[commentIdx];
            comment.Note = "This is a comment attached to the merged range A1:B2";

            // ------------------------------------------------------------
            // 4. Add a threaded comment to the comment we just created
            // ------------------------------------------------------------
            int threadedIdx = comment.ThreadedComments.Add("Threaded comment text goes here.", author);
            ThreadedComment threadedComment = comment.ThreadedComments[threadedIdx];
            threadedComment.Notes = "Updated threaded comment text.";
            threadedComment.CreatedTime = DateTime.Now;

            // ------------------------------------------------------------
            // 5. Center the comment inside the merged cell
            // ------------------------------------------------------------
            const double commentWidth = 250;   // width in points (approx. pixels)
            const double commentHeight = 120;  // height in points (approx. pixels)

            // Set the size of the comment shape (cast to int because the API expects int)
            comment.CommentShape.Width = (int)commentWidth;
            comment.CommentShape.Height = (int)commentHeight;

            // Calculate total pixel width/height of the merged range
            double mergedWidthPx = 0;
            for (int col = 0; col < 2; col++) // columns A and B
                mergedWidthPx += worksheet.Cells.GetColumnWidthPixel(col);

            double mergedHeightPx = 0;
            for (int row = 0; row < 2; row++) // rows 1 and 2
                mergedHeightPx += worksheet.Cells.GetRowHeightPixel(row);

            // Compute offsets to center the comment box
            double offsetX = (mergedWidthPx - commentWidth) / 2;
            double offsetY = (mergedHeightPx - commentHeight) / 2;

            // Position the comment shape relative to the top‑left cell of the merged range
            comment.CommentShape.Left = (int)offsetX;
            comment.CommentShape.Top = (int)offsetY;

            // ------------------------------------------------------------
            // 6. Save the workbook
            // ------------------------------------------------------------
            string outputPath = "MergedCellThreadedComment.xlsx";

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'.");
            Console.WriteLine("Threaded comment added to merged range A1:B2 and centered.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
