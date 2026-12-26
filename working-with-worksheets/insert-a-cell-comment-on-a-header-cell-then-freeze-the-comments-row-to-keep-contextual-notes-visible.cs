using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Output file name
        const string outputFile = "CommentAndFreezeDemo.xlsx";

        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // 2. Populate header cells
            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Price");

            // 3. Insert a comment on the header cell A1
            int commentIdx = sheet.Comments.Add("A1");
            Comment headerComment = sheet.Comments[commentIdx];
            headerComment.Note = "This column lists product names.";
            headerComment.IsVisible = true; // keep the comment always visible

            // 4. Freeze the row that contains the comment (row 1)
            // FreezePanes(row, column, freezedRows, freezedColumns)
            // Freeze the top 1 row (row index 1 is the first row after the frozen pane)
            sheet.FreezePanes(1, 0, 1, 0);
            // Equivalent call using cell name:
            // sheet.FreezePanes("A2", 1, 0);

            // 5. Save the workbook
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}