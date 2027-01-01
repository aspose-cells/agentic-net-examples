// Title: Rotate an Excel comment shape to display text vertically (top-to-bottom) with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set comment text vertical orientation | how to rotate comment shape 90 degrees Aspose.Cells | display Excel comment top to bottom using Aspose.Cells .NET | comment shape rotation angle Aspose.Cells example | adjust comment shape size after rotating in Aspose.Cells
// Tags: CommentShape.RotationAngle property Aspose.Cells | vertical comment text layout Aspose.Cells .NET | CommentShape.TextDirection left-to-right workaround | modify comment shape dimensions post-rotation | Excel comment orientation technique Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SetCommentTextDirection
{
    // The example creates a workbook, adds a comment to cell A1, accesses its CommentShape, sets TextDirection to LeftToRight, rotates the shape 90° to simulate top‑to‑bottom text, adjusts the shape's width and height, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "CommentTextDirectionDemo.xlsx";

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Put some value in the target cell (A1)
                worksheet.Cells["A1"].PutValue("Cell with comment");

                // Add a comment to cell A1
                int commentIndex = worksheet.Comments.Add("A1");
                Comment comment = worksheet.Comments[commentIndex];
                comment.Note = "This comment will be displayed vertically.";

                // Retrieve the underlying shape of the comment
                CommentShape commentShape = comment.CommentShape;

                if (commentShape == null)
                {
                    Console.WriteLine("Failed to obtain the CommentShape. The API may have changed.");
                    return;
                }

                // Set a supported text direction (e.g., LeftToRight) and rotate the shape
                // to achieve a vertical layout, as TextDirectionType does not include TopToBottom.
                commentShape.TextDirection = TextDirectionType.LeftToRight;
                commentShape.RotationAngle = 90; // Rotate 90 degrees for vertical appearance

                // Optionally adjust the shape size so the rotated text is fully visible
                commentShape.Width = 150;   // width in pixels
                commentShape.Height = 300;  // height in pixels

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
