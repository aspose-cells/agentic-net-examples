using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Path to the output PDF file
            const string outputPdf = "CommentsInPlace.pdf";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Add some sample data
            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Price");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(1.20);
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(0.80);

            // Add comments to cells
            int idxA2 = sheet.Comments.Add("A2");
            Comment commentA2 = sheet.Comments[idxA2];
            commentA2.Note = "Header for product names";

            int idxB2 = sheet.Comments.Add("B2");
            Comment commentB2 = sheet.Comments[idxB2];
            commentB2.Note = "Price in USD";

            int idxA3 = sheet.Comments.Add("A3");
            Comment commentA3 = sheet.Comments[idxA3];
            commentA3.Note = "Another fruit";

            // Print comments in place
            sheet.PageSetup.PrintComments = PrintCommentsType.PrintInPlace;

            // Output all comment texts to the console
            Console.WriteLine("Cell comments in the worksheet:");
            foreach (Comment c in sheet.Comments)
            {
                // Use Comment.Row and Comment.Column to get the cell address
                int row = c.Row;
                int col = c.Column;
                string address = sheet.Cells[row, col].Name;
                Console.WriteLine($"{address}: {c.Note}");
            }

            // Ensure the output directory exists (handle possible null)
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPdf));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook as PDF – comments will appear in place on the printed page
            workbook.Save(outputPdf, SaveFormat.Pdf);
            Console.WriteLine($"Workbook saved as PDF with in‑place comments: {outputPdf}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}