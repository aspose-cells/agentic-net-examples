using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (or load an existing one if needed)
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a comment to cell D4
            int commentIndex = worksheet.Comments.Add("D4");
            Comment comment = worksheet.Comments[commentIndex];
            comment.Note = "Review required before final submission.";
            comment.IsVisible = true; // Make the comment visible by default

            // Save the workbook to a file
            string outputFile = "CommentDemo.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Comment successfully added to D4 and workbook saved as '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}