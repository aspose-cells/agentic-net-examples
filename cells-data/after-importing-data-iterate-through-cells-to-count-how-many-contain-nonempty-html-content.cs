using System;
using System.Data;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // -------------------------------------------------
            // Step 1: Prepare sample data (DataTable) with HTML comments
            // -------------------------------------------------
            DataTable dt = new DataTable("Products");
            dt.Columns.Add("ID", typeof(int));
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Price", typeof(double));

            DataRow row = dt.NewRow();
            row["ID"] = 1;
            row["Name"] = "Apple";
            row["Price"] = 1.20;
            dt.Rows.Add(row);

            row = dt.NewRow();
            row["ID"] = 2;
            row["Name"] = "Orange";
            row["Price"] = 0.80;
            dt.Rows.Add(row);

            // Import the DataTable into the worksheet starting at cell A1
            cells.ImportData(dt, 0, 0, new ImportTableOptions { IsFieldNameShown = true });

            // -------------------------------------------------
            // Step 2: Add HTML comments to some cells
            // -------------------------------------------------
            // Comment with HTML content
            int idx1 = worksheet.Comments.Add("B2");
            Comment comment1 = worksheet.Comments[idx1];
            comment1.Author = "Author";
            comment1.Note = "This is a <b>bold</b> comment.";
            comment1.HtmlNote = "<p>This is a <b>bold</b> comment.</p>";

            // Comment without HTML (plain text)
            int idx2 = worksheet.Comments.Add("B3");
            Comment comment2 = worksheet.Comments[idx2];
            comment2.Author = "Author";
            comment2.Note = "Plain text comment.";
            comment2.HtmlNote = string.Empty; // empty HTML

            // -------------------------------------------------
            // Step 3: Iterate through all used cells and count non‑empty HTML comments
            // -------------------------------------------------
            int nonEmptyHtmlCommentCount = 0;

            // Determine the used range
            int maxRow = cells.MaxDataRow;
            int maxColumn = cells.MaxDataColumn;

            for (int rowIndex = 0; rowIndex <= maxRow; rowIndex++)
            {
                for (int colIndex = 0; colIndex <= maxColumn; colIndex++)
                {
                    Cell cell = cells[rowIndex, colIndex];
                    Comment comment = cell.Comment;
                    if (comment != null && !string.IsNullOrWhiteSpace(comment.HtmlNote))
                    {
                        // Trim to ensure we are not counting whitespace‑only HTML
                        string html = comment.HtmlNote.Trim();
                        if (html.Length > 0)
                        {
                            nonEmptyHtmlCommentCount++;
                        }
                    }
                }
            }

            Console.WriteLine($"Total cells with non‑empty HTML comments: {nonEmptyHtmlCommentCount}");

            // -------------------------------------------------
            // Optional: Save the workbook to verify the result manually
            // -------------------------------------------------
            workbook.Save("OutputWithComments.xlsx", SaveFormat.Xlsx);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}