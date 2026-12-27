using System;
using System.Data;
using System.Text.RegularExpressions;
using Aspose.Cells;

class ImportHtmlExample
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Prepare a DataTable with HTML content
            DataTable dt = new DataTable();
            dt.Columns.Add("HtmlColumn", typeof(string));
            dt.Rows.Add("<b>Bold Text</b>");
            dt.Rows.Add("<a href=\"https://example.com\">Link</a>");
            dt.Rows.Add("<div><p>Paragraph</p></div>");

            // Strip HTML tags from the DataTable values before import
            foreach (DataRow row in dt.Rows)
            {
                if (row[0] is string html)
                {
                    // Remove any HTML tags using a simple regex
                    row[0] = Regex.Replace(html, "<[^>]+>", string.Empty);
                }
            }

            // Manually import the cleaned DataTable into the worksheet
            // Write column header
            sheet.Cells[0, 0].PutValue(dt.Columns[0].ColumnName);

            // Write data rows
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                sheet.Cells[i + 1, 0].PutValue(dt.Rows[i][0]);
            }

            // Verify that HTML tags have been removed from the imported cells
            for (int row = 0; row < dt.Rows.Count; row++)
            {
                string cellValue = sheet.Cells[row + 1, 0].StringValue; // +1 to skip header row

                // Use a simple regex to detect any remaining HTML tags
                bool containsHtmlTag = Regex.IsMatch(cellValue, "<[^>]+>");

                Console.WriteLine($"Cell A{row + 2}: \"{cellValue}\"");
                Console.WriteLine(containsHtmlTag
                    ? "  -> HTML tags were NOT removed."
                    : "  -> HTML tags successfully removed.");
            }

            // Save the workbook to a file (optional, demonstrates lifecycle usage)
            string outputPath = "ImportHtmlResult.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}