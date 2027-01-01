// Title: Set the font color of Excel comments authored by Alice to green using Aspose.Cells Shape.Font.Color in C#
// Common Searches: Aspose.Cells C# change comment font color for a specific author | How to set green text color for Excel comments written by Alice using Aspose.Cells | Update comment shape font color based on author name in .NET | C# iterate through worksheet comments and modify font color with Aspose.Cells | Change Excel comment text color programmatically for author Alice
// Tags: Aspose.Cells comment shape font color | C# filter comments by author Aspose.Cells | set comment text color green Aspose.Cells | modify Excel comment font color .NET | comment author based formatting Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace UpdateCommentFontColor
{
    // The example loads a workbook, walks through each worksheet's comments, selects those whose Author equals "Alice", retrieves the associated comment shape, and changes its Font.Color to Color.Green before saving the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Load the workbook; if the file does not exist, create a sample workbook with comments
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // Process each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all comments in the worksheet
                    foreach (Comment comment in sheet.Comments)
                    {
                        // Check the author name (case‑sensitive as per Aspose.Cells behavior)
                        if (string.Equals(comment.Author, "Alice", StringComparison.Ordinal))
                        {
                            // Obtain the shape that represents the comment
                            Shape commentShape = comment.CommentShape;
                            if (commentShape != null)
                            {
                                // Update the font color of the comment's text to green
                                commentShape.Font.Color = Color.Green;
                                Console.WriteLine($"Updated comment authored by Alice to green. Note: \"{comment.Note}\"");
                            }
                            else
                            {
                                Console.WriteLine("Warning: Comment has no associated shape.");
                            }
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with updated comment colors to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some cells
            ws.Cells["A1"].PutValue("Item");
            ws.Cells["B1"].PutValue("Price");
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(2.5);
            ws.Cells["A3"].PutValue("Orange");
            ws.Cells["B3"].PutValue(1.8);

            // Add comments with different authors
            int idx1 = ws.Comments.Add("A2");
            ws.Comments[idx1].Author = "Alice";
            ws.Comments[idx1].Note = "Check the price later.";

            int idx2 = ws.Comments.Add("B2");
            ws.Comments[idx2].Author = "Bob";
            ws.Comments[idx2].Note = "Discount applied.";

            int idx3 = ws.Comments.Add("A3");
            ws.Comments[idx3].Author = "Alice";
            ws.Comments[idx3].Note = "Seasonal fruit.";

            // Ensure the comment shapes have the initial text
            foreach (Comment c in ws.Comments)
            {
                Shape shape = c.CommentShape;
                if (shape != null)
                {
                    shape.TextBody.Text = c.Note;
                }
            }

            return wb;
        }
    }
}
