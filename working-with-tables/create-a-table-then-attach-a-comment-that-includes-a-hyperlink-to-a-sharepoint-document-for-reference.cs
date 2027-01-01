using Aspose.Cells;
using Aspose.Cells.Tables;
using System;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some data that will become the table
            sheet.Cells["A1"].PutValue("ID");
            sheet.Cells["B1"].PutValue("Name");
            sheet.Cells["A2"].PutValue(1);
            sheet.Cells["B2"].PutValue("Alice");
            sheet.Cells["A3"].PutValue(2);
            sheet.Cells["B3"].PutValue("Bob");

            // Define the range for the table (A1:B3)
            int firstRow = 0;      // zero‑based index
            int firstColumn = 0;
            int totalRows = 3;
            int totalColumns = 2;

            // Add a ListObject (table) to the worksheet; the last parameter indicates that the range has a header row
            int tableIndex = sheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
            ListObject table = sheet.ListObjects[tableIndex];
            table.DisplayName = "Employees";
            table.ShowHeaderRow = true;
            // ShowTotalRow property is not available in this version; total row is hidden by default

            // Add a comment to cell B2
            int commentIndex = sheet.Comments.Add("B2");
            Comment comment = sheet.Comments[commentIndex];
            comment.Note = "See the detailed document for more information.";

            // Attach a hyperlink to the comment shape that points to a SharePoint document
            if (comment.CommentShape != null)
            {
                comment.CommentShape.Hyperlink.Address = "https://sharepoint.company.com/sites/docs/EmployeeDetails.docx";
            }

            // Save the workbook
            workbook.Save("TableWithComment.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}