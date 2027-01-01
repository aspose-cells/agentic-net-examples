using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // {CreateWorkbook}
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet ws = workbook.Worksheets[0];

            // Populate some sample data
            for (int i = 0; i < 20; i++)
            {
                for (int j = 0; j < 10; j++)
                {
                    ws.Cells[i, j].PutValue($"R{i}C{j}");
                }
            }

            // Define the visible display range (e.g., B2:E6)
            CellArea displayArea = new CellArea
            {
                StartRow = 1,      // Row index is zero‑based (B2 starts at row 1)
                StartColumn = 1,   // Column index is zero‑based (B column is 1)
                EndRow = 5,        // Row 6 -> index 5
                EndColumn = 4      // Column E -> index 4
            };

            // Set the print area as an alternative to display range (ViewOptions not available in this version)
            ws.PageSetup.PrintArea = "B2:E6";

            // Enumerate only cells within the defined range
            for (int row = displayArea.StartRow; row <= displayArea.EndRow; row++)
            {
                for (int col = displayArea.StartColumn; col <= displayArea.EndColumn; col++)
                {
                    Cell cell = ws.Cells[row, col];
                    // Example processing: output cell address and value
                    Console.WriteLine($"Cell {cell.Name}: {cell.StringValue}");
                }
            }

            // {SaveWorkbook}
            workbook.Save("Result.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}