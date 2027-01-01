using Aspose.Cells;
using Aspose.Cells.Drawing;
using System;
using System.Drawing;
using System.IO;

namespace AsposeCellsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Load workbook if the input file exists; otherwise create a new workbook
                Workbook workbook = File.Exists(inputPath) ? new Workbook(inputPath) : new Workbook();

                // Get the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                int targetColumn = 6; // Column G (zero‑based index)

                // Iterate through all comments on the worksheet
                foreach (Comment comment in sheet.Comments)
                {
                    // Process only comments that are in column G
                    if (comment.Column == targetColumn)
                    {
                        try
                        {
                            // Change the font color of the entire comment text to blue
                            comment.CommentShape.Font.Color = Color.Blue;
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to modify comment at row {comment.Row + 1}: {ex.Message}");
                        }
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}