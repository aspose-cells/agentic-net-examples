// Title: Insert a multi‑line threaded comment with preserved line breaks into cell H2 using Aspose.Cells for .NET (C#)
// Common Searches: c# Aspose.Cells add threaded comment with line breaks to a specific cell | how to keep newline characters in Aspose.Cells threaded comments | write a multi line comment to Excel cell H2 with Aspose.Cells .NET | example of creating a threaded comment author and multi line text in Aspose.Cells | add a threaded comment to cell H2 while retaining formatting in C#
// Tags: add threaded comment Aspose.Cells C# | multi line comment Excel Aspose.Cells | preserve newline in Excel comment Aspose.Cells | threaded comment author Aspose.Cells | write comment to cell H2 Aspose.Cells

using System;
using Aspose.Cells;

namespace ThreadedCommentMultiLineDemo
{
    // The sample creates a new workbook, builds a multi‑line string using Environment.NewLine, adds a threaded comment author, and inserts a threaded comment containing the multi‑line text into cell H2 (row 1, column 7). It then retrieves the comment to verify that line breaks are retained, prints the comment text to the console, and saves the workbook as ThreadedCommentMultiLine.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Target cell H2 (zero‑based indices)
                int targetRow = 1;    // row index
                int targetColumn = 7; // column index

                // Prepare multi‑line comment text
                string multiLineText = string.Join(Environment.NewLine,
                    "First line of the comment",
                    "Second line of the comment",
                    "Third line of the comment");

                // Add a threaded comment author
                int authorId = workbook.Worksheets.ThreadedCommentAuthors.Add(
                    "John Doe", "john.doe@example.com", "Provider1");
                ThreadedCommentAuthor author = workbook.Worksheets.ThreadedCommentAuthors[authorId];

                // Add a threaded comment directly to cell H2 (creates the underlying comment if needed)
                worksheet.Comments.AddThreadedComment(targetRow, targetColumn, multiLineText, author);

                // Retrieve the added threaded comment to demonstrate line‑break preservation
                ThreadedCommentCollection threadedComments = worksheet.Comments.GetThreadedComments(targetRow, targetColumn);
                if (threadedComments != null && threadedComments.Count > 0)
                {
                    ThreadedComment threadedComment = threadedComments[0];

                    Console.WriteLine("Threaded comment added to cell H2 with the following text:");
                    Console.WriteLine("----------------------------------------------------------");
                    Console.WriteLine(threadedComment.Notes);
                    Console.WriteLine("----------------------------------------------------------");
                }

                // Save the workbook
                string outputPath = "ThreadedCommentMultiLine.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
