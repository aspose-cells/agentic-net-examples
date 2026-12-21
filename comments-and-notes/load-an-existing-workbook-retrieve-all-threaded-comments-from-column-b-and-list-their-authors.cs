// Title: C# example: load an Excel workbook and list authors of threaded comments in column B using Aspose.Cells
// Common Searches: Aspose.Cells C# read threaded comment authors from a specific column | How to filter Excel comments by column and get author names with Aspose.Cells | C# enumerate threaded comments in column B of an Excel worksheet | Load workbook and retrieve threaded comment authors using Aspose.Cells .NET | Iterate worksheet comments and display author of each thread in Aspose.Cells
// Tags: Aspose.Cells load workbook | Aspose.Cells enumerate threaded comments | Aspose.Cells filter comments by column | Aspose.Cells retrieve comment author | C# Excel threaded comments extraction

using System;
using System.IO;
using Aspose.Cells;

// This C# program demonstrates how to open an existing Excel file with Aspose.Cells, access the first worksheet, iterate through all comments, filter those located in column B, retrieve each comment's ThreadedCommentCollection, and output the cell address along with the author name of every threaded comment, while handling missing files and runtime exceptions.
class Program
{
    static void Main(string[] args)
    {
        // Determine the workbook file to load.
        // If a path is supplied as the first command‑line argument it is used,
        // otherwise a default file name is assumed (the file must exist in the working directory).
        string workbookPath = args.Length > 0 ? args[0] : "InputWorkbook.xlsx";

        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(workbookPath);

            // Work with the first worksheet (adjust index if needed).
            Worksheet worksheet = workbook.Worksheets[0];

            // Column B has zero‑based index 1.
            const int targetColumnIndex = 1;

            bool anyThreadedComments = false;

            // Iterate through all comments in the worksheet.
            foreach (Comment comment in worksheet.Comments)
            {
                // Check whether the comment belongs to column B.
                if (comment.Column == targetColumnIndex)
                {
                    // Retrieve the threaded comments attached to this comment.
                    ThreadedCommentCollection threadedComments = comment.ThreadedComments;

                    if (threadedComments != null && threadedComments.Count > 0)
                    {
                        anyThreadedComments = true;

                        // Build cell address (e.g., "B2") from row/column indices.
                        string cellAddress = worksheet.Cells[comment.Row, comment.Column].Name;

                        Console.WriteLine($"Cell {cellAddress} has {threadedComments.Count} threaded comment(s):");

                        // List each threaded comment's author.
                        for (int i = 0; i < threadedComments.Count; i++)
                        {
                            ThreadedComment tc = threadedComments[i];
                            string authorName = tc.Author != null ? tc.Author.Name : "<No Author>";
                            Console.WriteLine($"  - Thread {i + 1}: Author = {authorName}");
                        }
                    }
                }
            }

            if (!anyThreadedComments)
            {
                Console.WriteLine("No threaded comments were found in column B.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An exception occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
