// Title: Iterate a ThreadedCommentCollection to display each comment’s text, author, and creation time with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells iterate threaded comments in a specific cell | retrieve author name and created timestamp from Excel threaded comments using Aspose.Cells | list all notes from a ThreadedCommentCollection in .NET | display threaded comment details (text, author, date) with Aspose.Cells API | read Excel cell A1 threaded comments programmatically in C#
// Tags: iterate threaded comments Aspose.Cells | read comment author Aspose.Cells .NET | extract comment timestamp C# | list Excel threaded comments cell A1 | access ThreadedCommentCollection API

using System;
using System.IO;
using Aspose.Cells;

namespace ThreadedCommentViewer
{
    // The example loads or creates a workbook, adds sample threaded comments to cell A1, retrieves the ThreadedCommentCollection for that cell, iterates through each ThreadedComment, and prints the comment text, author name, and creation timestamp before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that will be used/created
            string workbookPath = "ThreadedCommentsDemo.xlsx";

            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a new one and add sample threaded comments
            if (File.Exists(workbookPath))
            {
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded existing workbook: {workbookPath}");
            }
            else
            {
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Create a threaded comment author
                int authorIdx = workbook.Worksheets.ThreadedCommentAuthors.Add(
                    "Demo Author",          // Name
                    "demo.author@example.com", // UserId (e‑mail)
                    "DemoProvider");       // ProviderId

                ThreadedCommentAuthor author = workbook.Worksheets.ThreadedCommentAuthors[authorIdx];

                // Add a few threaded comments to cell A1 (row 0, column 0)
                sheet.Comments.AddThreadedComment(0, 0, "First threaded comment", author);
                sheet.Comments.AddThreadedComment(0, 0, "Second threaded comment", author);
                sheet.Comments.AddThreadedComment(0, 0, "Third threaded comment", author);

                // Save the workbook so that subsequent runs can load it
                workbook.Save(workbookPath);
                Console.WriteLine($"Created new workbook with sample threaded comments: {workbookPath}");
            }

            // Work with the first worksheet (index 0)
            Worksheet worksheet = workbook.Worksheets[0];

            // Choose the cell that contains threaded comments.
            // In this example we use cell A1 (row 0, column 0).
            int targetRow = 0;
            int targetColumn = 0;

            // Retrieve the collection of threaded comments for the specified cell
            ThreadedCommentCollection threadedComments = worksheet.Comments.GetThreadedComments(targetRow, targetColumn);

            if (threadedComments == null || threadedComments.Count == 0)
            {
                Console.WriteLine("No threaded comments found in the specified cell.");
            }
            else
            {
                Console.WriteLine($"Threaded comments in cell {CellsHelper.CellIndexToName(targetRow, targetColumn)}:");
                foreach (ThreadedComment comment in threadedComments)
                {
                    string text = comment.Notes ?? string.Empty;
                    string authorName = comment.Author?.Name ?? "Unknown Author";
                    DateTime created = comment.CreatedTime;

                    Console.WriteLine($"- Text   : {text}");
                    Console.WriteLine($"  Author : {authorName}");
                    Console.WriteLine($"  Created: {created}");
                }
            }

            // Optional: Save any changes (e.g., if you added new comments during this run)
            workbook.Save(workbookPath);
        }
    }
}
