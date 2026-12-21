// Title: How to count all threaded comments in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells count threaded comments in an Excel workbook | Get total number of threaded comments from .xlsx file using Aspose.Cells | Iterate through worksheet comments to sum threaded comment count with Aspose.Cells | Aspose.Cells API to retrieve threaded comment collection size in C# | Calculate total threaded comment count across all sheets in a workbook using Aspose.Cells
// Tags: threaded comment aggregation Aspose.Cells | worksheet comment enumeration C# | ThreadedCommentCollection usage Aspose.Cells | load .xlsx workbook Aspose.Cells | sum comment threads across sheets C#

using System;
using System.IO;
using Aspose.Cells;

namespace ThreadedCommentCounter
{
    // The example loads an Excel workbook with Aspose.Cells, walks through each worksheet and its comments, adds up the Count of each comment's ThreadedComments collection, and prints the total number of threaded comments found in the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ThreadedCommentCounter <workbook_path>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                int totalThreadedComments = 0;

                // Iterate through each worksheet
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    // Iterate through each comment in the worksheet
                    foreach (Comment comment in worksheet.Comments)
                    {
                        // Each comment may contain a collection of threaded comments
                        ThreadedCommentCollection threadedComments = comment.ThreadedComments;

                        if (threadedComments != null)
                        {
                            totalThreadedComments += threadedComments.Count;
                        }
                    }
                }

                Console.WriteLine($"Total number of threaded comments in \"{Path.GetFileName(workbookPath)}\": {totalThreadedComments}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
