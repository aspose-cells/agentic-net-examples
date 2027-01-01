// Title: How to set an Excel comment’s text direction to Right-to-Left with Aspose.Cells for .NET (C#)
// Common Searches: how to set right-to-left text direction for a comment using Aspose.Cells C# | Aspose.Cells example for changing comment shape TextDirection to RTL | C# code to enable bidirectional language support in Excel comments with Aspose.Cells | setting RTL text direction on Excel comment shape and resizing it in .NET | Aspose.Cells CommentShape TextDirection property tutorial
// Tags: Aspose.Cells comment shape RTL orientation | right-to-left comment text direction .NET Excel | set RTL text direction for Excel comment shape | bidirectional language support in Aspose.Cells comments | adjust comment shape dimensions Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SetCommentTextDirection
{
    // The sample creates a workbook, adds a comment with Arabic text to cell A1, retrieves the associated CommentShape, sets its TextDirection property to RightToLeft, optionally resizes the shape, and saves the file as an .xlsx workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Put some sample text into a cell (A1) where we will add a comment
                worksheet.Cells["A1"].PutValue("Hello, world!");

                // Add a comment to cell A1
                // The Add method returns the index of the newly added comment
                int commentIndex = worksheet.Comments.Add("A1");
                Comment comment = worksheet.Comments[commentIndex];

                // Set the comment text
                comment.Note = "مثال على نص من اليمين إلى اليسار"; // Arabic example

                // Access the shape that represents the comment
                // CommentShape derives from Shape and provides drawing‑related properties
                CommentShape commentShape = comment.CommentShape;

                // Set the text direction of the comment shape to RightToLeft
                // TextDirectionType is defined in Aspose.Cells namespace
                commentShape.TextDirection = TextDirectionType.RightToLeft;

                // Optional: adjust the size of the comment shape so the text fits nicely
                commentShape.Width = 200;
                commentShape.Height = 100;

                // Save the workbook to a file
                string outputPath = "CommentRightToLeft.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The comment's text direction is set to RightToLeft.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
