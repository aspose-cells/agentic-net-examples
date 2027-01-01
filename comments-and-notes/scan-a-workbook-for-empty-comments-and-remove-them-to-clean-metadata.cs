// Title: C# program to purge empty cell comments from an Excel workbook with Aspose.Cells
// Common Searches: C# code to delete comments that have no text in an Excel file using Aspose.Cells | how to clean up blank notes in worksheets with Aspose.Cells .NET | remove all comment objects with empty Note property from a workbook programmatically | iterate over worksheet comment collection and eliminate empty entries Aspose.Cells | Aspose.Cells example for stripping whitespace‑only comments from Excel workbooks
// Tags: purge empty comment notes Aspose.Cells C# | comment collection pruning Aspose.Cells | delete null or whitespace comments Excel workbook | Aspose.Cells comment removal loop example | programmatic comment metadata sanitization .NET

using System;
using System.IO;
using Aspose.Cells;

namespace RemoveEmptyComments
{
    // Loads an Excel workbook, walks each worksheet's CommentCollection, removes any comment whose Note is null, empty, or whitespace, saves the cleaned file, and reports the total number of empty comments removed.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Error: No input workbook path supplied.");
                Console.WriteLine("Usage: RemoveEmptyComments.exe <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : inputPath;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                int totalRemoved = 0;

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // The Comments property returns a CommentCollection
                    CommentCollection comments = sheet.Comments;

                    // Iterate backwards so that removal does not affect the loop index
                    for (int i = comments.Count - 1; i >= 0; i--)
                    {
                        Comment comment = comments[i];

                        // A comment is considered empty if its Note is null, empty or whitespace
                        if (string.IsNullOrWhiteSpace(comment.Note))
                        {
                            comments.RemoveAt(i);
                            totalRemoved++;
                        }
                    }
                }

                // Save the cleaned workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Processing complete. Removed {totalRemoved} empty comment(s).");
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
