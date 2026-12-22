using Aspose.Cells;
using System;
using System.Data;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Prepare a DataTable containing HTML formatted strings
            DataTable dt = new DataTable();
            dt.Columns.Add("HtmlColumn", typeof(string));
            dt.Rows.Add("<b>Bold Text</b>");
            dt.Rows.Add("<i>Italic Text</i>");
            dt.Rows.Add("<font color='red'>Red Text</font>");

            // Import the DataTable into the worksheet starting at cell A1 (row 0, column 0)
            // Aspose.Cells does not have ImportDataTable in some versions, so we insert manually.
            for (int r = 0; r < dt.Rows.Count; r++)
            {
                // Write the column header if required (first row)
                if (r == 0)
                {
                    sheet.Cells[0, 0].PutValue(dt.Columns[0].ColumnName);
                }

                // Write the data value
                sheet.Cells[r + 1, 0].PutValue(dt.Rows[r][0]);
            }

            // Save the workbook
            workbook.Save("PreserveHtmlExample.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}