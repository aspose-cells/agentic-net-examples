// Title: Set the font color of an Excel comment to red with Aspose.Cells for .NET (C#)
// Common Searches: how to set Excel comment text color to red using Aspose.Cells C# | Aspose.Cells change comment font color programmatically | C# example for modifying comment shape font color in a workbook | set comment font color in .xlsx file with Aspose.Cells .NET | change color of comment text in Excel using Aspose.Cells API
// Tags: Aspose.Cells comment font color | comment shape formatting .NET | Excel comment text color C# | modify comment appearance Aspose.Cells | change comment font color workbook

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ChangeCommentFontColor
{
    // Creates a new workbook, adds a comment to cell B2, accesses the comment's Shape via CommentShape, sets the Shape's Font.Color to Color.Red, and saves the file as an .xlsx workbook.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "CommentFontColorDemo.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Put some data into a cell (optional, just for context)
                worksheet.Cells["B2"].PutValue("Sample Data");

                // 3. Add a comment to cell B2
                int commentIndex = worksheet.Comments.Add("B2");
                Comment comment = worksheet.Comments[commentIndex];
                comment.Note = "This is a comment whose font color will be changed to red.";

                // 4. Retrieve the shape that represents the comment
                Shape commentShape = comment.CommentShape;

                // 5. Change the font color of the comment text to red
                //    Use the Shape's Font property to set the color.
                commentShape.Font.Color = Color.Red;

                // 6. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The comment font color has been set to red.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
