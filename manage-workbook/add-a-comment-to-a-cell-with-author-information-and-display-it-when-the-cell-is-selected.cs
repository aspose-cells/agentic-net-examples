// Title: Add a comment with author to a cell and display it on selection using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add comment with author to a specific cell | show Excel cell comment only when the cell is selected using Aspose.Cells | set comment.IsVisible false and reveal on click Aspose.Cells .NET | programmatically create a hidden comment with author in a workbook Aspose.Cells | how to attach author name to a cell comment in Aspose.Cells C#
// Tags: cell comment author Aspose.Cells C# | hide comment until cell selected Aspose.Cells | Aspose.Cells comment.IsVisible property | worksheet comments API Aspose.Cells | save workbook with comments Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new workbook, adds a comment authored by "Jane Doe" to cell B2, sets the comment to be hidden (IsVisible = false) so it appears only when the cell is selected, and saves the file as CommentWithAuthorDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();                     // creates a blank workbook
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "DemoSheet";

            // Add sample data to the cell that will receive the comment
            worksheet.Cells["B2"].PutValue("Sample Text");

            // -----------------------------------------------------------------
            // 2. Add a comment to cell B2 with author information
            // -----------------------------------------------------------------
            // The Comments collection is zero‑based. Add returns the index of the new comment.
            int commentIndex = worksheet.Comments.Add("B2");
            Comment comment = worksheet.Comments[commentIndex];

            // Set the comment text and author
            comment.Note = "This comment was added programmatically.";
            comment.Author = "Jane Doe";

            // Make the comment hidden by default; it will appear when the cell is selected
            comment.IsVisible = false;

            // -----------------------------------------------------------------
            // 3. Save the workbook
            // -----------------------------------------------------------------
            const string outputPath = "CommentWithAuthorDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            Console.WriteLine($"Comment added to B2 with author \"{comment.Author}\".");
        }
        catch (Exception ex)
        {
            // Report any runtime errors
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
