// Title: Add a threaded comment authored by John to cell A1 in a new workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add threaded comment to a specific cell with custom author | How to create a workbook and insert a threaded comment by John using Aspose.Cells | Set threaded comment author in Aspose.Cells .NET example | Saving an Excel file with threaded comments using Aspose.Cells C# | Threaded comment API Aspose.Cells add comment to A1
// Tags: add threaded comment Aspose.Cells C# | threaded comment author Aspose.Cells | create workbook with comments Aspose.Cells | save workbook as xlsx Aspose.Cells | threaded comment API .NET

using System;
using Aspose.Cells;

// The sample creates a new Workbook, registers a threaded comment author named John, adds a threaded comment authored by John to cell A1 on the first worksheet, and saves the workbook as 'ThreadedCommentDemo.xlsx' in XLSX format using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a threaded comment author named John
            // Parameters: name, userId (email or any identifier), providerId (optional, can be any string)
            int authorId = workbook.Worksheets.ThreadedCommentAuthors.Add("John", "john@example.com", "1");
            ThreadedCommentAuthor johnAuthor = workbook.Worksheets.ThreadedCommentAuthors[authorId];

            // Add a threaded comment to cell A1 (row 0, column 0)
            // Parameters: row index, column index, comment text, author object
            worksheet.Comments.AddThreadedComment(0, 0, "This is a threaded comment from John.", johnAuthor);

            // Save the workbook
            string outputPath = "ThreadedCommentDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
