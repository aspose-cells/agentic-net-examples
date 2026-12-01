// Title: Embed a PNG image as a custom background for an Excel cell comment using Aspose.Cells for .NET (C#)
// Common Searches: how to set a PNG as the background of an Excel comment with Aspose.Cells C# | Aspose.Cells C# example for adding an image to a comment shape fill | load image bytes and apply as texture fill to a comment in Aspose.Cells | set comment shape FillType to Texture and assign image data in Aspose.Cells | embed picture into Excel comment background programmatically using Aspose.Cells
// Tags: comment shape texture fill Aspose.Cells | embed png into Excel comment background C# | load image bytes for shape fill Aspose.Cells | set comment filltype to texture Aspose.Cells | Aspose.Cells comment shape image data assignment

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace EmbedImageInCommentBackground
{
    // The sample creates a new workbook, adds a comment to cell A1, reads a PNG file into a byte array, retrieves the comment's Shape object, sets its Fill.FillType to Texture, assigns the image bytes to the TextureFill.ImageData, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            const string workbookPath = "CommentWithImageBackground.xlsx";
            const string imagePath = "background_image.png";

            // Verify that the image file exists.
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file \"{imagePath}\" not found.");
                return;
            }

            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add a comment to cell A1.
                int commentIndex = worksheet.Comments.Add("A1");
                Comment comment = worksheet.Comments[commentIndex];
                comment.Note = "This comment has a custom background image.";

                // 3. Load the image bytes.
                byte[] imageBytes = File.ReadAllBytes(imagePath);

                // 4. Get the shape that represents the comment.
                Shape commentShape = comment.CommentShape;

                // 5. Set the fill type to texture and assign the image data.
                commentShape.Fill.FillType = FillType.Texture;
                commentShape.Fill.TextureFill.ImageData = imageBytes;

                // Optional: adjust comment size if needed (omitted to avoid System.Drawing dependency).

                // 6. Save the workbook.
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{workbookPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while embedding the image into the comment background:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
