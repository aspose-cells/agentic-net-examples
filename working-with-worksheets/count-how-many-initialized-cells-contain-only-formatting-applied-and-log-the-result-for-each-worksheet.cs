using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFormattingCount
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Change this path to point to your file.
            string inputPath = "input.xlsx";

            // Verify that the file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Get the default style of the workbook for comparison.
                Style defaultStyle = workbook.DefaultStyle;

                // Iterate through each worksheet.
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    int formattedOnlyCellCount = 0;

                    // Determine the used range based on data cells.
                    // If there is no data, MaxDataRow/Column return -1.
                    int maxRow = worksheet.Cells.MaxDataRow;
                    int maxCol = worksheet.Cells.MaxDataColumn;

                    // If there is no data, scan a reasonable default range.
                    if (maxRow < 0) maxRow = 999;   // first 1000 rows
                    if (maxCol < 0) maxCol = 25;    // first 26 columns (A-Z)

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = worksheet.Cells[row, col];

                            // Skip cells that contain any value or formula.
                            if (cell.Type != CellValueType.IsNull)
                                continue;

                            // Check if the cell has any non‑default formatting.
                            if (HasNonDefaultFormatting(cell, defaultStyle))
                            {
                                formattedOnlyCellCount++;
                            }
                        }
                    }

                    Console.WriteLine($"Worksheet \"{worksheet.Name}\": {formattedOnlyCellCount} initialized cells contain only formatting.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Determines whether a cell has formatting that differs from the workbook's default style.
        /// Only a subset of style properties are compared; extend this method if you need a more exhaustive check.
        /// </summary>
        /// <param name="cell">The cell to examine.</param>
        /// <param name="defaultStyle">The default workbook style.</param>
        /// <returns>True if the cell has any formatting different from the default; otherwise false.</returns>
        private static bool HasNonDefaultFormatting(Cell cell, Style defaultStyle)
        {
            // Retrieve the cell's style.
            Style style = cell.GetStyle();

            // Font properties.
            if (style.Font.Name != defaultStyle.Font.Name) return true;
            if (style.Font.Size != defaultStyle.Font.Size) return true;
            if (style.Font.IsBold != defaultStyle.Font.IsBold) return true;
            if (style.Font.IsItalic != defaultStyle.Font.IsItalic) return true;
            if (style.Font.Color != defaultStyle.Font.Color) return true;
            if (style.Font.Underline != defaultStyle.Font.Underline) return true;

            // Fill and pattern.
            if (style.ForegroundColor != defaultStyle.ForegroundColor) return true;
            if (style.BackgroundColor != defaultStyle.BackgroundColor) return true;
            if (style.Pattern != defaultStyle.Pattern) return true;

            // Alignment.
            if (style.HorizontalAlignment != defaultStyle.HorizontalAlignment) return true;
            if (style.VerticalAlignment != defaultStyle.VerticalAlignment) return true;
            if (style.IsTextWrapped != defaultStyle.IsTextWrapped) return true;

            // If none of the checked properties differ, consider the formatting default.
            return false;
        }
    }
}