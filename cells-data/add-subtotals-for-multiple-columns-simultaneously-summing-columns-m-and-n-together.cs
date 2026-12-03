// Title: Add SUM subtotals for columns M and N while grouping by column A using Aspose.Cells for .NET (C#)
// Common Searches: how to use Aspose.Cells Subtotal method to sum columns M and N in C# | C# example for adding group subtotals to multiple columns with Aspose.Cells | apply SUM subtotals on columns M and N while grouping by the first column using Aspose.Cells | Aspose.Cells code to subtotal several columns based on a grouping column in an Excel worksheet | add subtotal rows for columns M and N in an existing .xlsx file with Aspose.Cells for .NET
// Tags: Aspose.Cells subtotal multiple columns | SUM subtotal for columns M and N | C# apply subtotal to worksheet | group rows by column A Aspose.Cells | define cell area for subtotal Aspose.Cells

using System;
using Aspose.Cells;

// The sample loads an Excel workbook, defines the data range, groups rows by column A, and uses Aspose.Cells' Subtotal method with the SUM function to add subtotal rows for columns M (index 12) and N (index 13). The modified workbook is then saved.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths. You can pass them as command‑line arguments.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output_with_subtotals.xlsx";

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);
            Worksheet sheet = workbook.Worksheets[0]; // work with the first worksheet

            // Determine the used range of the sheet.
            int firstRow = sheet.Cells.MinRow;               // usually 0 (header row)
            int lastRow = sheet.Cells.MaxDataRow;            // last row that contains data
            int firstCol = sheet.Cells.MinColumn;            // usually 0 (column A)
            int lastCol = sheet.Cells.MaxDataColumn;         // last column that contains data

            // -----------------------------------------------------------------
            // Subtotal configuration
            // -----------------------------------------------------------------
            // 1. Row that contains column names (header). Assuming the first row.
            int columnNameRowIndex = firstRow;

            // 2. Number of data rows (excluding the header row).
            int dataRows = lastRow - columnNameRowIndex;

            // 3. Column to group by. Example: column A (index 0).
            int groupByColumnIndex = 0;

            // 4. Columns to subtotal: M and N.
            //    Column indexes are zero‑based: A=0, B=1, …, M=12, N=13.
            int[] subtotalColumnIndexList = new int[] { 12, 13 };

            // 5. Define the area that contains the data (including the header row).
            CellArea area = new CellArea
            {
                StartRow = columnNameRowIndex,
                EndRow = lastRow,
                StartColumn = firstCol,
                EndColumn = lastCol
            };

            // Apply subtotal. The function used is SUM for both columns.
            sheet.Cells.Subtotal(area, groupByColumnIndex, ConsolidationFunction.Sum, subtotalColumnIndexList);

            // Save the workbook with the newly added subtotal rows.
            workbook.Save(outputPath);
            Console.WriteLine($"Subtotals added successfully. File saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            // Report any errors without hiding them.
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
