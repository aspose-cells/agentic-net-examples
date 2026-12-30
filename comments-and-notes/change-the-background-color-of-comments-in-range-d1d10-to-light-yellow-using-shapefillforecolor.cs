using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace CommentBackgroundColorDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook. If the file does not exist, a new workbook will be created.
            const string sourcePath = "CommentsDemo.xlsx";
            const string outputPath = "CommentsDemo_Colored.xlsx";

            Workbook workbook = null;

            // Try to load an existing workbook; otherwise create a new one.
            if (System.IO.File.Exists(sourcePath))
            {
                try
                {
                    workbook = new Workbook(sourcePath);
                    Console.WriteLine($"Loaded workbook from \"{sourcePath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook because the source file was not found.");
            }

            // Work with the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Ensure that cells D1:D10 have comments (add them if missing).
            for (int row = 0; row < 10; row++) // rows 0‑9 correspond to 1‑10 in Excel.
            {
                int col = 3; // Column D (zero‑based index).

                // If a comment does not exist, create one.
                if (worksheet.Comments[row, col] == null)
                {
                    // Add a simple comment.
                    Comment comment = worksheet.Comments[worksheet.Comments.Add(row, col)];
                    comment.Note = $"Comment for {CellsHelper.CellIndexToName(row, col)}";
                }

                // Retrieve the comment's shape.
                Comment existingComment = worksheet.Comments[row, col];
                Shape commentShape = existingComment.CommentShape;

                if (commentShape == null)
                {
                    Console.WriteLine($"Warning: Comment at {CellsHelper.CellIndexToName(row, col)} has no shape.");
                    continue;
                }

                // Set the background (fill) color of the comment shape to LightYellow.
                // The FillFormat property returns an MsoFillFormat object.
                commentShape.FillFormat.ForeColor = Color.LightYellow;
            }

            // Save the modified workbook.
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}