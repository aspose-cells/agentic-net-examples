using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace CommentRichTextDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path where the output workbook will be saved
                string outputPath = "CommentRichText.xlsx";

                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the cell address where the comment will be placed
                string cellAddress = "T8";

                // Add a comment to the specified cell
                int commentIndex = worksheet.Comments.Add(cellAddress);
                Comment comment = worksheet.Comments[commentIndex];

                // Full comment text containing both bold and italic parts
                string commentText = "Bold text and Italic text";

                // Assign the plain text to the comment (required before accessing the shape)
                comment.Note = commentText;

                // Access the comment shape to apply rich‑text formatting
                CommentShape commentShape = comment.CommentShape;

                // Set the entire comment text (required before formatting)
                commentShape.Text = commentText;

                // Apply bold formatting to the word "Bold"
                // Create a Font object from the shape and modify its properties
                Font boldFont = commentShape.Font;
                boldFont.IsBold = true;
                // Apply the font to the specific range within the comment text
                commentShape.FormatCharacters(0, 4, boldFont, new StyleFlag { Font = true });

                // Apply italic formatting to the word "Italic"
                Font italicFont = commentShape.Font;
                italicFont.IsItalic = true;
                // "Italic" starts at index 14 and has length 6
                commentShape.FormatCharacters(14, 6, italicFont, new StyleFlag { Font = true });

                // Save the workbook to the specified file
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"A comment with rich text has been added to cell {cellAddress}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}