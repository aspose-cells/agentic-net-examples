using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Create a new workbook (empty)
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a comment to cell A1
            // The Add method returns the index of the newly created comment in the collection
            int commentIndex = worksheet.Comments.Add("A1");

            // Retrieve the comment object
            Comment comment = worksheet.Comments[commentIndex];

            // Set the comment text
            comment.Note = "Review required before final submission";

            // Set the author of the comment
            comment.Author = "John Doe";

            // Make the comment visible (optional)
            comment.IsVisible = true;

            // Save the workbook to a file
            string outputPath = "CommentOnA1.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Comment added to A1 and workbook saved as '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}