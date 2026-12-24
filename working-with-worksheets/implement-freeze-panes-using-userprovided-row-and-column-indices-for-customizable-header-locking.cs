using System;
using Aspose.Cells;

namespace FreezePanesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Prompt user for row and column indices (1‑based as in Excel UI)
                Console.WriteLine("Enter the row index where the freeze should start (1‑based, e.g., 3 for row 3):");
                string rowInput = Console.ReadLine();
                Console.WriteLine("Enter the column index where the freeze should start (1‑based, e.g., 3 for column C):");
                string columnInput = Console.ReadLine();

                if (!int.TryParse(rowInput, out int startRow) || startRow < 1)
                {
                    Console.WriteLine("Invalid row index. It must be an integer greater than 0.");
                    return;
                }

                if (!int.TryParse(columnInput, out int startColumn) || startColumn < 1)
                {
                    Console.WriteLine("Invalid column index. It must be an integer greater than 0.");
                    return;
                }

                // The number of rows and columns to freeze must be <= the start indices.
                // For a typical header freeze we freeze everything above and to the left of the start cell.
                int frozenRows = startRow - 1;
                int frozenColumns = startColumn - 1;

                if (frozenRows == 0 && frozenColumns == 0)
                {
                    Console.WriteLine("Both frozen rows and columns would be zero. At least one must be non‑zero.");
                    return;
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "Data";

                // Populate some sample data to illustrate the effect
                for (int r = 0; r < 20; r++)
                {
                    for (int c = 0; c < 10; c++)
                    {
                        worksheet.Cells[r, c].PutValue($"R{r + 1}C{c + 1}");
                    }
                }

                // Apply freeze panes using the overload that takes row, column, frozenRows, frozenColumns
                // Row and column parameters are zero‑based indices of the cell where the split occurs.
                // Since the user supplied 1‑based indices, subtract 1 for the method call.
                worksheet.FreezePanes(startRow - 1, startColumn - 1, frozenRows, frozenColumns);

                // Save the workbook
                string outputPath = "FreezePanesOutput.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Freeze panes applied at cell ({startRow},{startColumn}) with {frozenRows} frozen rows and {frozenColumns} frozen columns.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}