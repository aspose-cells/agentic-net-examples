// Title: Embedding a PNG image as the background of an Excel comment using Aspose.Cells Shape.Fill.Texture in C#
// Common Searches: Aspose.Cells C# set picture as comment background in Excel | C# add image to Excel comment shape using Shape.Fill.Texture | Load PNG into worksheet and apply it to comment fill with Aspose.Cells | Resize Excel comment to match background image using Aspose.Cells | Assign picture data to comment texture fill in C# example
// Tags: Aspose.Cells comment shape texture fill | C# embed image in Excel comment background | set comment background picture Aspose.Cells | use worksheet picture collection for comment fill | adjust comment shape size to image dimensions

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace EmbedImageInCommentBackground
{
    // The sample checks for a PNG file, creates a workbook, adds a comment to cell A1, loads the image into the worksheet's picture collection, sets the comment's shape fill type to Texture, assigns the picture's image data to the texture fill, disables tiling, optionally resizes the comment shape to the image size, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            const string imagePath = "comment_bg.png";
            const string outputPath = "CommentWithImageBackground.xlsx";

            // Verify that the image file exists
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file \"{imagePath}\" not found.");
                return;
            }

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add some data to the cell that will hold the comment
                worksheet.Cells["A1"].PutValue("Cell with image background comment");

                // 3. Add a comment to cell A1
                int commentIndex = worksheet.Comments.Add("A1");
                Comment comment = worksheet.Comments[commentIndex];
                comment.Note = "This comment has a picture as its background.";

                // 4. Load the picture into the worksheet's picture collection
                int pictureIndex = worksheet.Pictures.Add(0, 0, imagePath);
                Picture picture = worksheet.Pictures[pictureIndex];

                // 5. Access the shape that represents the comment
                Shape commentShape = comment.CommentShape;

                // 6. Use a texture fill with the picture data as a custom texture
                commentShape.Fill.FillType = FillType.Texture;
                TextureFill textureFill = commentShape.Fill.TextureFill;
                // No need to set a preset TextureType; assigning ImageData makes it a custom texture
                textureFill.ImageData = picture.Data; // Assign picture bytes
                textureFill.IsTiling = false;        // Show full image without tiling

                // Optional: adjust the comment shape size so the picture is fully visible
                commentShape.Width = picture.OriginalWidth;
                commentShape.Height = picture.OriginalHeight;

                // 7. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
