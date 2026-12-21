// Title: Count threaded comments per author in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# count threaded comments by author in Excel file | retrieve author-wise threaded comment statistics from worksheet with Aspose.Cells | enumerate all threaded comments in a .xlsx using Aspose.Cells .NET API | C# program to list comment authors and comment counts in Excel workbook
// Tags: Aspose.Cells enumerate threaded comments | Excel worksheet comment author aggregation | C# dictionary tally comment counts | Aspose.Cells read worksheet comments | threaded comment author statistics .NET

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ThreadedCommentCounter
{
    // The example loads an Excel workbook with Aspose.Cells, selects the first worksheet, iterates through each cell's comment collection, extracts all threaded comments, and uses a case‑insensitive C# dictionary to count how many threaded comments each author has made, then outputs the author‑wise totals to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect the first argument to be the path to the Excel file.
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ThreadedCommentCounter <input.xlsx>");
                return;
            }

            string inputPath = args[0];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found - {inputPath}");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Choose the worksheet to process. Here we use the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Processing worksheet: {worksheet.Name}");

                // Dictionary to hold author name -> comment count.
                Dictionary<string, int> authorCommentCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

                // Iterate over all comments in the worksheet.
                CommentCollection comments = worksheet.Comments;
                for (int i = 0; i < comments.Count; i++)
                {
                    Comment comment = comments[i];

                    // Each comment may have a collection of threaded comments.
                    ThreadedCommentCollection threadedComments = comment.ThreadedComments;
                    if (threadedComments == null || threadedComments.Count == 0)
                        continue; // No threaded comments in this cell.

                    for (int j = 0; j < threadedComments.Count; j++)
                    {
                        ThreadedComment tComment = threadedComments[j];
                        string authorName = tComment.Author?.Name ?? "Unknown";

                        if (authorCommentCounts.ContainsKey(authorName))
                            authorCommentCounts[authorName]++;
                        else
                            authorCommentCounts[authorName] = 1;
                    }
                }

                // Output the results.
                Console.WriteLine("\nThreaded comment count per author:");
                if (authorCommentCounts.Count == 0)
                {
                    Console.WriteLine("No threaded comments found in the worksheet.");
                }
                else
                {
                    foreach (var kvp in authorCommentCounts)
                    {
                        Console.WriteLine($"Author: {kvp.Key} - Comments: {kvp.Value}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
