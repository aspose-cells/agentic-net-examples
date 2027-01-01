using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Path to the input workbook. Adjust as needed.
            string inputPath = "input.xlsx";

            // Load or create a workbook.
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                // Create a sample workbook with data and formatting.
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                Cells cells = ws.Cells;

                // Populate some data.
                cells["A1"].PutValue("Header");
                cells["B1"].PutValue("Value");
                cells["A2"].PutValue("Item1");
                cells["B2"].PutValue(10);
                cells["A3"].PutValue("Item2");
                cells["B3"].PutValue(20);

                // Apply formatting to cells that have no data (format‑only cells).
                Style fmtStyle = workbook.CreateStyle();
                fmtStyle.ForegroundColor = Color.Yellow;
                fmtStyle.Pattern = BackgroundType.Solid;
                fmtStyle.Font.IsBold = true;

                // Formatting‑only cells (no data)
                cells["C1"].SetStyle(fmtStyle);
                cells["D5"].SetStyle(fmtStyle);
                cells["F10"].SetStyle(fmtStyle);

                // Save the sample workbook for reference.
                workbook.Save(inputPath);
                Console.WriteLine($"Sample workbook created and saved to \"{inputPath}\".");
            }

            Worksheet worksheet = workbook.Worksheets[0];
            Cells wsCells = worksheet.Cells;

            // Count initialized cells before removing formatting‑only cells.
            int beforeCount = CountInitializedCells(worksheet);
            Console.WriteLine($"Initialized cells before removing formatting‑only cells: {beforeCount}");

            // Remove formatting‑only cells (cells that have no value/formula but have a style different from default).
            int removedFormattingCount = RemoveFormattingOnlyCells(worksheet);
            Console.WriteLine($"Formatting‑only cells cleared: {removedFormattingCount}");

            // Count initialized cells after removal.
            int afterCount = CountInitializedCells(worksheet);
            Console.WriteLine($"Initialized cells after removing formatting‑only cells: {afterCount}");

            // Show reduction.
            int reduction = beforeCount - afterCount;
            Console.WriteLine($"Reduction in initialized cells: {reduction}");

            // Optionally save the cleaned workbook.
            string outputPath = "output_cleaned.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Cleaned workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    /// <summary>
    /// Counts cells that are considered "initialized". A cell is initialized if it contains a value,
    /// a formula, or a style that differs from the default style.
    /// </summary>
    static int CountInitializedCells(Worksheet worksheet)
    {
        Cells cells = worksheet.Cells;

        // Determine the effective range to scan.
        int maxRow = cells.MaxDataRow;      // -1 if no data cells.
        int maxCol = cells.MaxDataColumn;   // -1 if no data cells.

        // If there are no data cells, fall back to the used range.
        if (maxRow < 0 || maxCol < 0)
        {
            maxRow = cells.Rows.Count - 1;
            maxCol = cells.Columns.Count - 1;
        }

        int count = 0;
        Style defaultStyle = worksheet.Workbook.CreateStyle();

        for (int row = 0; row <= maxRow; row++)
        {
            for (int col = 0; col <= maxCol; col++)
            {
                Cell cell = cells[row, col];
                bool hasValue = cell.Value != null && !(cell.Value is string s && string.IsNullOrEmpty(s));
                bool hasFormula = !string.IsNullOrEmpty(cell.Formula);
                bool hasNonDefaultStyle = !cell.GetStyle().Equals(defaultStyle);

                if (hasValue || hasFormula || hasNonDefaultStyle)
                {
                    count++;
                }
            }
        }

        return count;
    }

    /// <summary>
    /// Clears formatting from cells that contain no data (value or formula) but have a non‑default style.
    /// Returns the number of cells whose formatting was cleared.
    /// </summary>
    static int RemoveFormattingOnlyCells(Worksheet worksheet)
    {
        Cells cells = worksheet.Cells;

        int maxRow = cells.MaxDataRow;
        int maxCol = cells.MaxDataColumn;

        if (maxRow < 0 || maxCol < 0)
        {
            maxRow = cells.Rows.Count - 1;
            maxCol = cells.Columns.Count - 1;
        }

        int clearedCount = 0;
        Style defaultStyle = worksheet.Workbook.CreateStyle();

        for (int row = 0; row <= maxRow; row++)
        {
            for (int col = 0; col <= maxCol; col++)
            {
                Cell cell = cells[row, col];
                bool hasValue = cell.Value != null && !(cell.Value is string s && string.IsNullOrEmpty(s));
                bool hasFormula = !string.IsNullOrEmpty(cell.Formula);
                bool hasNonDefaultStyle = !cell.GetStyle().Equals(defaultStyle);

                // Identify formatting‑only cells.
                if (!hasValue && !hasFormula && hasNonDefaultStyle)
                {
                    // Reset to default style.
                    cell.SetStyle(defaultStyle);
                    clearedCount++;
                }
            }
        }

        return clearedCount;
    }
}