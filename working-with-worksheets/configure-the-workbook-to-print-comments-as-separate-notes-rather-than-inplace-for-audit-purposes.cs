using System;
using Aspose.Cells;

namespace PrintCommentsSeparateDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "AuditSheet";

                // Add some sample data
                worksheet.Cells["A1"].PutValue("Item");
                worksheet.Cells["B1"].PutValue("Price");
                worksheet.Cells["A2"].PutValue("Apple");
                worksheet.Cells["B2"].PutValue(2.5);
                worksheet.Cells["A3"].PutValue("Orange");
                worksheet.Cells["B3"].PutValue(1.8);

                // Add a comment to a cell (for demonstration)
                int commentIndex = worksheet.Comments.Add("B2");
                Comment comment = worksheet.Comments[commentIndex];
                comment.Note = "Price includes tax";

                // Configure the page setup to print comments as separate notes.
                // If the current Aspose.Cells version does not expose the
                // PrintAsSeparate enum value, use its underlying integer value (1).
                worksheet.PageSetup.PrintComments = (PrintCommentsType)1; // PrintCommentsType.PrintAsSeparate

                // (Optional) Define a print area to limit the printed range
                worksheet.PageSetup.PrintArea = "A1:B3";

                // Save the workbook to a file
                string outputPath = "CommentsPrintSeparate.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Comments will be printed as separate notes.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while configuring the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}