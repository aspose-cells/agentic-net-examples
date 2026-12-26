using System;
using Aspose.Cells;

namespace AuditCommentDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "AuditComment.xlsx";

            try
            {
                // Create a new workbook (or load an existing one if needed)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the target cell address
                const string targetCell = "F7";

                // Add a comment to the target cell
                int commentIndex = worksheet.Comments.Add(targetCell);
                Comment comment = worksheet.Comments[commentIndex];

                // Prepare audit information
                string author = "AuditSystem";
                string timestamp = DateTime.UtcNow.ToString("yyyy-MM-dd HH:mm:ss 'UTC'");
                string note = $"Audit entry created on {timestamp}";

                // Set comment properties
                comment.Author = author;
                comment.Note = note;
                comment.IsVisible = true; // Make the comment visible by default

                // Optional: you can also set the comment's title if required
                // comment.Title = "Audit Log";

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Comment successfully added to cell {targetCell} and workbook saved as \"{outputPath}\".");
                Console.WriteLine($"Author: {author}");
                Console.WriteLine($"Note: {note}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while adding the audit comment:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}