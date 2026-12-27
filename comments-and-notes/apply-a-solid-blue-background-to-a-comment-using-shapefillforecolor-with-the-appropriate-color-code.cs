using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ApplyBlueBackgroundToComment
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Put some data into a cell so the comment has a visible anchor
                worksheet.Cells["B2"].PutValue("Sample Data");

                // Add a comment to the cell B2
                int commentIndex = worksheet.Comments.Add("B2");
                Comment comment = worksheet.Comments[commentIndex];
                comment.Note = "This comment will have a solid blue background.";

                // Access the shape that represents the comment
                Shape commentShape = comment.CommentShape;

                // Set the fill color to solid blue using the correct FillFormat property
                commentShape.FillFormat.ForeColor = Color.FromArgb(0, 0, 255);

                // Optionally, set the border (line) color
                // commentShape.LineFormat.ForeColor = Color.Black;

                // Save the workbook to a file
                string outputPath = "CommentWithBlueBackground.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The comment on cell B2 now has a solid blue background.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while applying the blue background to the comment:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}