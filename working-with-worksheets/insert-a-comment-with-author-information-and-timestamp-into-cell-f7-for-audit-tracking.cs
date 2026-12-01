// Title: Insert an audit comment with author and timestamp into cell F7 using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add comment with author and current date to a specific cell | how to programmatically create visible Excel comment in cell F7 using Aspose.Cells | C# Aspose.Cells set comment author and make it visible by default | add audit trail comment to Excel worksheet with Aspose.Cells .NET | Aspose.Cells insert timestamped note into cell F7
// Tags: add timestamped comment Aspose.Cells .NET | set comment author visibility Excel | worksheet comments API Aspose.Cells | audit note insertion Excel cell | comment F7 Aspose.Cells example

using System;
using Aspose.Cells;

// The sample creates or loads a workbook, builds an audit comment containing the author name and current timestamp, adds the comment to cell F7, assigns the author, makes the comment visible, and saves the file as an Excel workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (or load an existing one)
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Author information
            string author = "AuditUser";

            // Timestamp for the comment
            string timestamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");

            // Compose the comment text
            string commentText = $"Audit entry by {author} on {timestamp}";

            // Add a comment to cell F7
            int commentIndex = worksheet.Comments.Add("F7");
            Comment comment = worksheet.Comments[commentIndex];
            comment.Note = commentText;      // The visible comment text
            comment.Author = author;         // Set the author name
            comment.IsVisible = true;        // Make the comment visible by default

            // Save the workbook
            string outputFile = "AuditComment.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Comment successfully added to F7 and workbook saved as '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
