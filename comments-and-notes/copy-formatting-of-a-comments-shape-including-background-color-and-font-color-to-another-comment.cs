// Title: How to copy Excel comment shape formatting (background fill and font color) from one cell to another using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy comment background fill from one cell to another | duplicate comment font color in Excel with Aspose.Cells .NET | transfer comment shape style between cells using Aspose.Cells API | copy Excel comment shape fill type programmatically in C# | set target comment formatting to match source comment Aspose.Cells
// Tags: comment shape fill copy Aspose.Cells | comment background color transfer .NET | comment font color replication C# | Aspose.Cells comment shape formatting | Excel comment style duplication using API

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace CommentFormattingCopy
{
    // The example loads a workbook, retrieves a comment from a source cell, ensures a target comment exists, and copies the source comment's shape fill type, solid fill color (if applicable), and font color to the target comment before saving the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "InputWithComments.xlsx";
            const string outputPath = "OutputWithCopiedCommentFormatting.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook that already contains at least two comments.
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0]; // work with the first worksheet

                const string sourceCell = "A1";
                const string targetCell = "B1";

                // Retrieve the source comment; if it does not exist, exit.
                Comment sourceComment = sheet.Comments[sourceCell];
                if (sourceComment == null)
                {
                    Console.WriteLine($"Source comment not found at {sourceCell}.");
                    return;
                }

                // Ensure the target comment exists; if not, create it.
                Comment targetComment = sheet.Comments[targetCell];
                if (targetComment == null)
                {
                    int targetIndex = sheet.Comments.Add(targetCell);
                    targetComment = sheet.Comments[targetIndex];
                    targetComment.Note = "Target comment (format will be copied).";
                }

                // Access the comment shapes.
                CommentShape sourceShape = sourceComment.CommentShape;
                CommentShape targetShape = targetComment.CommentShape;

                // Copy background fill type.
                targetShape.Fill.FillType = sourceShape.Fill.FillType;

                // If the fill is solid, copy the solid color.
                if (sourceShape.Fill.FillType == FillType.Solid && sourceShape.Fill.SolidFill != null && targetShape.Fill.SolidFill != null)
                {
                    targetShape.Fill.SolidFill.Color = sourceShape.Fill.SolidFill.Color;
                }

                // Copy font color (additional font attributes can be copied similarly).
                targetShape.Font.Color = sourceShape.Font.Color;

                // Save the workbook with the updated formatting.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Formatting copied successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while copying comment formatting:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
