// Title: C# example: Change Excel comment font colors by author using Aspose.Cells and save as a new workbook
// Common Searches: how to set comment font color based on author in Aspose.Cells C# | Aspose.Cells iterate over worksheet comments and change text color | C# code to apply conditional font colors to Excel cell comments with Aspose | save modified workbook after updating comment colors using Aspose.Cells | example of using CellsHelper to get comment address in Aspose.Cells C#
// Tags: Aspose.Cells comment font color modification | C# iterate worksheet comments Aspose | conditional comment styling based on author | save workbook after comment updates Aspose.Cells | CellsHelper retrieve comment cell address

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace CommentFontColorUpdater
{
    // This C# program loads an XLSX workbook with Aspose.Cells, loops through every worksheet and its comments, assigns a font color according to the comment author (Alice → Red, Bob → Blue, Charlie → Green, others → Black), logs each change with the cell address, and saves the updated workbook to a new file while handling missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Adjust these paths as needed for your environment.
            string inputFile = "input.xlsx";
            string outputFile = "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine($"Workbook \"{inputFile}\" loaded successfully.");

                // Iterate through all worksheets in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // The Comments collection holds all cell comments on the worksheet.
                    foreach (Comment comment in sheet.Comments)
                    {
                        // Determine the new font color based on the comment author.
                        // You can extend this logic with more authors or different colors.
                        Color newColor;

                        switch (comment.Author?.Trim())
                        {
                            case "Alice":
                                newColor = Color.Red;
                                break;
                            case "Bob":
                                newColor = Color.Blue;
                                break;
                            case "Charlie":
                                newColor = Color.Green;
                                break;
                            default:
                                // Use a neutral color for unknown authors.
                                newColor = Color.Black;
                                break;
                        }

                        // Apply the color to the comment's font.
                        comment.Font.Color = newColor;

                        // Retrieve the cell address (e.g., "A1") using row and column indices.
                        string cellAddress = CellsHelper.CellIndexToName(comment.Row, comment.Column);

                        Console.WriteLine(
                            $"Worksheet \"{sheet.Name}\": Comment at {cellAddress} " +
                            $"by \"{comment.Author}\" font color set to {newColor.Name}.");
                    }
                }

                // Save the modified workbook to a new file.
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with updated comment colors to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
