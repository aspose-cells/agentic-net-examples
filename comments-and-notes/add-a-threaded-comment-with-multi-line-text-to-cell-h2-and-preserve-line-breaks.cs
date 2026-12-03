// Title: Add a multi‑line threaded comment to cell H2 in an Excel workbook with Aspose.Cells for .NET (C#) while preserving line breaks
// Common Searches: C# Aspose.Cells add threaded comment with newline characters to a specific cell | preserve line breaks in Excel threaded comments using Aspose.Cells .NET | how to insert a multi‑line threaded comment into cell H2 with Aspose.Cells | Aspose.Cells threaded comment author example C# | save workbook with threaded comments preserving formatting Aspose.Cells
// Tags: Aspose.Cells add threaded comment C# | multi line threaded comment Excel | preserve newline in Excel comment Aspose | threaded comment author API Aspose.Cells | save workbook with threaded comments .NET

using System;
using Aspose.Cells;

// The example creates a new workbook, registers a threaded comment author, defines a multi‑line string using \r\n, adds a threaded comment to cell H2, verifies that line breaks are retained, and saves the file as ThreadedCommentMultiLine.xlsx.
class Program
{
    static void Main()
    {
        // Path to output file
        const string outputPath = "ThreadedCommentMultiLine.xlsx";

        // Create a new workbook
        Workbook workbook = new Workbook();

        // Access the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // Add a threaded comment author (name, email, userId)
        int authorId = workbook.Worksheets.ThreadedCommentAuthors.Add(
            "John Doe",               // Author name
            "john.doe@example.com",   // Email (optional)
            "JD001");                 // User ID (optional)

        ThreadedCommentAuthor author = workbook.Worksheets.ThreadedCommentAuthors[authorId];

        // Define multi‑line comment text. Use \r\n to keep line breaks.
        string multiLineText = "First line of comment\r\nSecond line of comment\r\nThird line of comment";

        // Add a threaded comment to cell H2 (row index 1, column index 7)
        // Row and column are zero‑based.
        worksheet.Comments.AddThreadedComment(1, 7, multiLineText, author);

        // Optional: retrieve the comment to demonstrate that line breaks are preserved
        Comment comment = worksheet.Comments[worksheet.Comments.Count - 1];
        ThreadedComment threaded = comment.ThreadedComments[0];
        Console.WriteLine("Threaded comment added to H2 with the following text:");
        Console.WriteLine(threaded.Notes);

        // Save the workbook
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved to \"{outputPath}\".");
    }
}
