using System;
using System.IO;
using Aspose.Cells;

namespace RemoveFormattingOnlyCells
{
    class Program
    {
        /// <summary>
        /// Determines whether a cell contains any data (value or formula).
        /// </summary>
        private static bool IsCellDataEmpty(Cell cell)
        {
            // Cell.Type == CellValueType.IsNull indicates no value or formula.
            return cell.Type == CellValueType.IsNull;
        }

        /// <summary>
        /// Removes formatting from cells that are empty (no data).
        /// </summary>
        private static void RemoveFormattingOnlyCells(Worksheet worksheet, Style defaultStyle)
        {
            Cells cells = worksheet.Cells;

            // Determine scanning bounds. Use MaxDataRow/Column and fallback to a reasonable default area.
            int maxRow = Math.Max(cells.MaxDataRow, cells.MaxRow);
            int maxColumn = Math.Max(cells.MaxDataColumn, cells.MaxColumn);

            if (maxRow < 0) maxRow = 99;      // default area when worksheet is completely empty
            if (maxColumn < 0) maxColumn = 25;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxColumn; col++)
                {
                    Cell cell = cells[row, col];

                    // If the cell has no data, reset its style to the workbook's default style.
                    if (IsCellDataEmpty(cell))
                    {
                        cell.SetStyle(defaultStyle);
                    }
                }
            }
        }

        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: RemoveFormattingOnlyCells <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Use the workbook's default style.
                Style defaultStyle = workbook.DefaultStyle;

                // Process each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    try
                    {
                        Console.WriteLine($"Processing worksheet: {sheet.Name}");
                        RemoveFormattingOnlyCells(sheet, defaultStyle);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing sheet '{sheet.Name}': {ex.Message}");
                    }
                }

                // Save the optimized workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}