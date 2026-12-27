using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the input workbook (if you have one). If the file does not exist,
        // a new workbook with sample data will be created.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        Workbook workbook = null;

        try
        {
            if (File.Exists(inputPath))
            {
                Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                workbook = new Workbook(inputPath);
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];

                // Populate some sample data across several columns
                ws.Cells["A1"].PutValue("ID");
                ws.Cells["B1"].PutValue("Name");
                ws.Cells["C1"].PutValue("Score");
                ws.Cells["D1"].PutValue("Remarks");

                ws.Cells["A2"].PutValue(1);
                ws.Cells["B2"].PutValue("Alice");
                ws.Cells["C2"].PutValue(85);
                ws.Cells["D2"].PutValue("Good");

                ws.Cells["A3"].PutValue(2);
                ws.Cells["B3"].PutValue("Bob");
                ws.Cells["C3"].PutValue(92);
                ws.Cells["D3"].PutValue("Excellent");

                // Add an extra column with data to demonstrate dynamic detection
                ws.Cells["E2"].PutValue("ExtraInfo");
                ws.Cells["E3"].PutValue("MoreInfo");
            }

            // Work with the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Determine the maximum column index that contains data.
            // MaxDataColumn returns a zero‑based index, or -1 if the sheet is empty.
            int maxDataColumn = worksheet.Cells.MaxDataColumn;

            if (maxDataColumn < 0)
            {
                Console.WriteLine("The worksheet does not contain any data. No freeze panes will be applied.");
            }
            else
            {
                // Freeze all columns up to and including the column that holds the last piece of data.
                // FreezePanes(row, column, freezedRows, freezedColumns)
                // We freeze rows = 0 (no frozen rows) and columns = maxDataColumn + 1.
                // The split cell is the first cell after the frozen area.
                int splitRow = 0;                     // topmost row (no frozen rows)
                int splitColumn = maxDataColumn + 1;  // column after the last data column
                int frozenRows = 0;
                int frozenColumns = maxDataColumn + 1;

                Console.WriteLine($"Maximum data column index (zero‑based): {maxDataColumn}");
                Console.WriteLine($"Freezing first {frozenColumns} column(s).");

                worksheet.FreezePanes(splitRow, splitColumn, frozenRows, frozenColumns);
            }

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}