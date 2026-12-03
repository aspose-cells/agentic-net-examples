// Title: How to retrieve and log the creation time of a threaded comment with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# get created time of a threaded comment | retrieve timestamp of a threaded comment in a worksheet using Aspose.Cells | log threaded comment creation date with Aspose.Cells .NET API | access ThreadedComment.CreatedTime property in C# code | save workbook after reading threaded comment creation time Aspose.Cells
// Tags: Aspose.Cells ThreadedComment.CreatedTime | C# retrieve threaded comment timestamp | log threaded comment creation time Aspose.Cells | add threaded comment author Aspose.Cells | save workbook with threaded comments .NET

using System;
using Aspose.Cells;

namespace ThreadedCommentCreatedTimeDemo
{
    // The example creates a workbook, adds a threaded comment author and a regular comment, attaches a threaded comment, reads its CreatedTime property, writes the timestamp to the console, and saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a threaded comment author (if none exists, this creates one)
                int authorIndex = workbook.Worksheets.ThreadedCommentAuthors.Add(
                    "Demo Author",          // Name
                    "demo.author@example.com", // UserId (email)
                    "DemoProvider");        // ProviderId
                ThreadedCommentAuthor author = workbook.Worksheets.ThreadedCommentAuthors[authorIndex];

                // Add a regular comment to cell A1 (required to host threaded comments)
                int commentIndex = worksheet.Comments.Add("A1");
                Comment comment = worksheet.Comments[commentIndex];

                // Add a threaded comment to the comment
                int threadedCommentIndex = comment.ThreadedComments.Add("This is a threaded comment.", author);
                ThreadedComment threadedComment = comment.ThreadedComments[threadedCommentIndex];

                // Retrieve the creation time of the threaded comment
                DateTime createdTime = threadedComment.CreatedTime;

                // Log the creation time
                Console.WriteLine($"Threaded comment created at: {createdTime:O}");

                // Optionally, save the workbook to verify the comment persists
                string outputPath = "ThreadedCommentCreatedTimeDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Log any unexpected errors
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
