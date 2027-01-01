// Title: Read and list authors of threaded comments in each worksheet with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells retrieve author name from Excel threaded comments | How to enumerate threaded comment authors in an Excel workbook using Aspose.Cells | Get user ID and provider ID of Excel comment threads with Aspose.Cells .NET | List all threaded comment authors per worksheet in a .xlsx file using C# | Aspose.Cells example to read Excel comment thread metadata in .NET
// Tags: Aspose.Cells get threaded comment authors | C# enumerate worksheet comment threads | extract Excel comment author metadata .NET | list threaded comment details per cell | read author name userId providerId Aspose.Cells

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace ThreadedCommentAuthorLister
{
    // The sample loads an Excel workbook, iterates through each worksheet, and for every comment that contains threaded comments it prints the cell address together with the author’s Name, UserId, and ProviderId, effectively listing all threaded comment authors in the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input workbook path.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!System.IO.File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets in the workbook.
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Worksheet: \"{worksheet.Name}\"");

                    // The Comments collection contains all comments (including threaded comments) for the worksheet.
                    CommentCollection comments = worksheet.Comments;

                    if (comments == null || comments.Count == 0)
                    {
                        Console.WriteLine("  No comments found in this worksheet.");
                        continue;
                    }

                    bool anyThreaded = false;

                    // Iterate over each comment.
                    for (int i = 0; i < comments.Count; i++)
                    {
                        Comment comment = comments[i];

                        // Each comment may have a collection of threaded comments.
                        ThreadedCommentCollection threadedComments = comment.ThreadedComments;

                        if (threadedComments == null || threadedComments.Count == 0)
                        {
                            // No threaded comments for this comment; skip.
                            continue;
                        }

                        anyThreaded = true;

                        // Determine the cell address of the comment for reporting.
                        string cellAddress = CellsHelper.CellIndexToName(comment.Row, comment.Column);

                        // Iterate over each threaded comment.
                        for (int j = 0; j < threadedComments.Count; j++)
                        {
                            ThreadedComment tComment = threadedComments[j];
                            ThreadedCommentAuthor author = tComment.Author;

                            // Guard against null author (should not happen, but be defensive).
                            string authorName = author?.Name ?? "<unknown>";
                            string userId = author?.UserId ?? "<none>";
                            string providerId = author?.ProviderId ?? "<none>";

                            Console.WriteLine($"  Cell: {cellAddress}, Threaded Comment #{j + 1}");
                            Console.WriteLine($"    Author Name   : {authorName}");
                            Console.WriteLine($"    Author UserId : {userId}");
                            Console.WriteLine($"    Provider Id   : {providerId}");
                        }
                    }

                    if (!anyThreaded)
                    {
                        Console.WriteLine("  No threaded comments found in this worksheet.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
