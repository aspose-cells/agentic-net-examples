// Title: C# code to delete Excel threaded comments older than 30 days using Aspose.Cells
// Common Searches: Aspose.Cells C# delete threaded comments older than 30 days | How to remove Excel comments created before a certain date with Aspose.Cells | Filter and purge old threaded comments in an Excel workbook using .NET | Iterate through worksheets to clean up outdated comments with Aspose.Cells | Remove Excel threaded comments based on CreatedTime property in C#
// Tags: threaded comment removal Aspose.Cells | delete comments by creation date .NET | Excel workbook comment cleanup C# | worksheet iteration for comment management | Aspose.Cells filter comments by age

using System;
using System.IO;
using Aspose.Cells;

namespace RemoveOldThreadedComments
{
    // The program loads an Excel workbook, calculates a cutoff date 30 days ago, iterates each worksheet's comments, checks each threaded comment's CreatedTime, removes comments older than the cutoff, and saves the cleaned workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: RemoveOldThreadedComments <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Define the cutoff date (30 days ago from now)
                DateTime cutoffDate = DateTime.Now.AddDays(-30);
                Console.WriteLine($"Removing threaded comments created before {cutoffDate:u}...");

                // Iterate through all worksheets
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    CommentCollection comments = worksheet.Comments;

                    // Iterate through each comment in the worksheet
                    for (int cIdx = 0; cIdx < comments.Count; cIdx++)
                    {
                        Comment comment = comments[cIdx];
                        ThreadedCommentCollection threadedComments = comment.ThreadedComments;

                        // Iterate backwards so removal does not affect the loop index
                        for (int tIdx = threadedComments.Count - 1; tIdx >= 0; tIdx--)
                        {
                            ThreadedComment tComment = threadedComments[tIdx];
                            DateTime created = tComment.CreatedTime;

                            if (created < cutoffDate)
                            {
                                // Get cell address for logging
                                string cellName = CellsHelper.CellIndexToName(comment.Row, comment.Column);
                                Console.WriteLine($"Removing comment in cell {cellName} (Author: {tComment.Author?.Name ?? "Unknown"}, Created: {created:u})");
                                // Remove the threaded comment at the current index
                                threadedComments.RemoveAt(tIdx);
                            }
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
