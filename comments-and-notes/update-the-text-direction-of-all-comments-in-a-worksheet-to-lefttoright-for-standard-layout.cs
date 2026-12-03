// Title: How to change all Excel comment text directions to LeftToRight using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set comment text direction left to right for all worksheets | programmatically update Excel comment orientation to LeftToRight with Aspose.Cells | iterate through worksheet comments and change TextDirectionType in .NET | convert right-to-left comment shape to left-to-right using Aspose.Cells API | bulk modify Excel comment text direction in C# Aspose.Cells example
// Tags: Aspose.Cells comment shape orientation | set TextDirectionType LeftToRight .NET | bulk modify worksheet comments C# | iterate Excel comments Aspose.Cells | update Excel comment direction programmatically

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace UpdateCommentTextDirection
{
    // The sample loads an Excel workbook (creating one with a right‑to‑left comment if needed), iterates over every worksheet, and sets each comment's CommentShape.TextDirection to TextDirectionType.LeftToRight, then saves the modified file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Ensure the input file exists; if not, create a sample workbook with a comment
            if (!File.Exists(inputPath))
            {
                try
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                    return;
                }
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook '{inputPath}' loaded successfully.");

                // Process each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    UpdateCommentsTextDirection(sheet);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"All comment text directions updated and workbook saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
            }
        }

        /// <param name="sheet">The worksheet to process.</param>
        private static void UpdateCommentsTextDirection(Worksheet sheet)
        {
            // Iterate through all comments safely
            foreach (Comment comment in sheet.Comments)
            {
                // Set the text direction of the comment shape
                comment.CommentShape.TextDirection = TextDirectionType.LeftToRight;
            }
        }

        /// <summary>
        /// Creates a simple workbook with a single comment for demonstration purposes.
        /// </summary>
        /// <param name="path">File path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Put some text in A1
            ws.Cells["A1"].PutValue("Cell with comment");

            // Add a comment to A1
            int commentIndex = ws.Comments.Add("A1");
            Comment comment = ws.Comments[commentIndex];
            comment.Note = "This is a sample comment.";

            // Set an initial text direction (RightToLeft) to demonstrate the change
            comment.CommentShape.TextDirection = TextDirectionType.RightToLeft;

            // Save the sample workbook
            wb.Save(path);
        }
    }
}
