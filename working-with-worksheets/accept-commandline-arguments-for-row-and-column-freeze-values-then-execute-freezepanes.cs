using System;
using Aspose.Cells;

namespace FreezePanesDemo
{
    class Program
    {
        /// <summary>
        /// Usage:
        ///   FreezePanesDemo.exe &lt;row&gt; &lt;column&gt; [frozenRows] [frozenColumns]
        ///   - row and column specify the cell where the split occurs (1‑based index as used by Aspose.Cells).
        ///   - frozenRows and frozenColumns are optional; if omitted they default to the same values as row and column.
        /// Example:
        ///   FreezePanesDemo.exe 3 3          // freezes 3 rows and 3 columns at cell C3
        ///   FreezePanesDemo.exe 5 4 2 1      // freezes 2 rows and 1 column at cell E5
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: FreezePanesDemo.exe <row> <column> [frozenRows] [frozenColumns]");
                return;
            }

            // Parse required arguments
            if (!int.TryParse(args[0], out int row) || row < 0)
            {
                Console.WriteLine("Invalid row index. It must be a non‑negative integer.");
                return;
            }

            if (!int.TryParse(args[1], out int column) || column < 0)
            {
                Console.WriteLine("Invalid column index. It must be a non‑negative integer.");
                return;
            }

            // Parse optional arguments
            int frozenRows = row;
            int frozenColumns = column;

            if (args.Length >= 3 && int.TryParse(args[2], out int fr))
            {
                if (fr < 0)
                {
                    Console.WriteLine("Invalid frozenRows value. It must be non‑negative.");
                    return;
                }
                frozenRows = fr;
            }

            if (args.Length >= 4 && int.TryParse(args[3], out int fc))
            {
                if (fc < 0)
                {
                    Console.WriteLine("Invalid frozenColumns value. It must be non‑negative.");
                    return;
                }
                frozenColumns = fc;
            }

            // Validate that row/column and frozen values obey Aspose.Cells rules
            if (row == 0 && column == 0)
            {
                Console.WriteLine("Both row and column cannot be zero simultaneously.");
                return;
            }

            if (frozenRows == 0 && frozenColumns == 0)
            {
                Console.WriteLine("Both frozenRows and frozenColumns cannot be zero simultaneously.");
                return;
            }

            if (frozenRows > row)
            {
                Console.WriteLine("frozenRows cannot be greater than row index.");
                return;
            }

            if (frozenColumns > column)
            {
                Console.WriteLine("frozenColumns cannot be greater than column index.");
                return;
            }

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Apply FreezePanes
                worksheet.FreezePanes(row, column, frozenRows, frozenColumns);
                Console.WriteLine($"FreezePanes applied at row {row}, column {column} with {frozenRows} frozen rows and {frozenColumns} frozen columns.");

                // Save the workbook
                string outputPath = "FreezePanesOutput.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while applying FreezePanes:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}