using System;
using System.IO;
using Aspose.Cells;

namespace FormattingOnlyCellChecker
{
    class Program
    {
        /// <summary>
        /// Determines whether the specified worksheet contains any cells that have formatting applied
        /// but do not contain a value (i.e., formatting‑only initialized cells).
        /// </summary>
        /// <param name="worksheet">The worksheet to examine.</param>
        /// <param name="workbook">The parent workbook (used to obtain the default style for comparison).</param>
        /// <returns>True if at least one formatting‑only cell is found; otherwise, false.</returns>
        static bool HasFormattingOnlyCells(Worksheet worksheet, Workbook workbook)
        {
            // Guard against null arguments
            if (worksheet == null) throw new ArgumentNullException(nameof(worksheet));
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));

            // Retrieve the default style once – this represents a cell with no explicit formatting.
            Style defaultStyle = workbook.DefaultStyle;

            // Determine the used range. MaxDataRow/Column return -1 when no cell contains data.
            // Formatting‑only cells are also considered “data” by Aspose.Cells, so this range
            // includes them. If both are -1, the sheet is completely empty.
            int maxRow = worksheet.Cells.MaxDataRow;
            int maxCol = worksheet.Cells.MaxDataColumn;

            if (maxRow < 0 || maxCol < 0)
                return false; // No cells at all.

            // Iterate through the used range.
            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = worksheet.Cells[row, col];

                    // A cell is considered empty when it has no value, no formula and its type is Null.
                    bool isEmpty = cell.Type == CellValueType.IsNull && string.IsNullOrEmpty(cell.Formula);

                    // Compare the cell's style with the default style; if they differ, formatting exists.
                    if (isEmpty && !cell.GetStyle().Equals(defaultStyle))
                    {
                        return true; // Found a formatting‑only cell.
                    }
                }
            }

            // No formatting‑only cells were found.
            return false;
        }

        static void Main(string[] args)
        {
            // Expect a single argument: the path to the Excel file to analyze.
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: FormattingOnlyCellChecker <path-to-workbook>");
                return;
            }

            string filePath = args[0];

            if (!File.Exists(filePath))
            {
                Console.WriteLine($"File not found: \"{filePath}\"");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(filePath);

                // For demonstration, we check the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                bool hasFormattingOnly = HasFormattingOnlyCells(worksheet, workbook);

                Console.WriteLine($"Worksheet \"{worksheet.Name}\" contains formatting‑only cells: {hasFormattingOnly}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing file \"{filePath}\": {ex.Message}");
            }
        }
    }
}