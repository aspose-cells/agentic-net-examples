// Title: How to count cells with non‑empty HTML strings after importing a DataTable into an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells count cells that contain HTML after importing a DataTable | iterate over used cells to detect HTML tags in Excel with Aspose.Cells | Aspose.Cells import DataTable and find non‑empty HTML content in cells | how to check for HTML markup in Excel cells using Aspose.Cells C# | count cells with '<' and '>' characters in a workbook created from a DataTable
// Tags: html cell counting Aspose.Cells | datatable import worksheet Aspose.Cells | html markup detection Excel C# | used cells iteration Aspose.Cells | non empty cell detection Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

// The example creates a workbook, imports a DataTable that includes plain text and HTML strings, iterates over all used cells, uses a simple '<' and '>' heuristic to identify non‑empty HTML content, counts those cells, outputs the total, and saves the file as ImportedDataWithHtml.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Prepare a DataTable with some HTML content in the cells
            DataTable dt = new DataTable("Products");
            dt.Columns.Add("ID", typeof(int));
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Description", typeof(string));

            // Row 1 – plain text
            DataRow row1 = dt.NewRow();
            row1["ID"] = 1;
            row1["Name"] = "Apple";
            row1["Description"] = "Fresh fruit";
            dt.Rows.Add(row1);

            // Row 2 – HTML content
            DataRow row2 = dt.NewRow();
            row2["ID"] = 2;
            row2["Name"] = "Banana";
            row2["Description"] = "<b>Yellow fruit</b>";
            dt.Rows.Add(row2);

            // Row 3 – empty description
            DataRow row3 = dt.NewRow();
            row3["ID"] = 3;
            row3["Name"] = "Carrot";
            row3["Description"] = "";
            dt.Rows.Add(row3);

            // Row 4 – HTML content
            DataRow row4 = dt.NewRow();
            row4["ID"] = 4;
            row4["Name"] = "Donut";
            row4["Description"] = "<i>Delicious treat</i>";
            dt.Rows.Add(row4);

            // Import the DataTable into the worksheet starting at cell A1
            ImportTableOptions importOptions = new ImportTableOptions
            {
                IsFieldNameShown = true // Show column headers
            };
            cells.ImportData(dt, 0, 0, importOptions);

            // Iterate through all used cells and count those that contain non‑empty HTML content
            int htmlCellCount = 0;
            int maxRow = cells.MaxDataRow;
            int maxCol = cells.MaxDataColumn;

            for (int r = 0; r <= maxRow; r++)
            {
                for (int c = 0; c <= maxCol; c++)
                {
                    Cell cell = cells[r, c];

                    // Check that the cell is not empty
                    if (cell.Type != CellValueType.IsNull && !string.IsNullOrEmpty(cell.StringValue))
                    {
                        string value = cell.StringValue.Trim();

                        // Simple heuristic: consider it HTML if it contains both '<' and '>'
                        if (value.Contains("<") && value.Contains(">"))
                        {
                            htmlCellCount++;
                        }
                    }
                }
            }

            Console.WriteLine($"Total cells containing non‑empty HTML content: {htmlCellCount}");

            // Save the workbook for verification (optional)
            workbook.Save("ImportedDataWithHtml.xlsx", SaveFormat.Xlsx);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
