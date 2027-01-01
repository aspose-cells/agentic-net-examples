using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate some sample data so the effect of freezing can be seen
            for (int r = 0; r < 30; r++)
            {
                for (int c = 0; c < 10; c++)
                {
                    worksheet.Cells[r, c].PutValue($"R{r + 1}C{c + 1}");
                }
            }

            // Freeze panes at the specified row and column (zero‑based indexes)
            // Example: freeze after row 2 and column 2 (i.e., first two rows/columns stay visible)
            FreezePanes(worksheet, 2, 2);

            // Save the workbook
            string outputPath = "FreezePanesDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    /// <summary>
    /// Encapsulates the FreezePanes logic for a worksheet.
    /// </summary>
    /// <param name="worksheet">The worksheet on which to apply the freeze.</param>
    /// <param name="row">Zero‑based row index where the freeze line starts.</param>
    /// <param name="column">Zero‑based column index where the freeze line starts.</param>
    /// <exception cref="ArgumentNullException">Thrown when worksheet is null.</exception>
    /// <exception cref="ArgumentOutOfRangeException">Thrown when row or column is negative.</exception>
    /// <exception cref="ArgumentException">Thrown when both row and column are zero (Aspose.Cells requires at least one non‑zero).</exception>
    static void FreezePanes(Worksheet worksheet, int row, int column)
    {
        if (worksheet == null)
            throw new ArgumentNullException(nameof(worksheet));

        if (row < 0)
            throw new ArgumentOutOfRangeException(nameof(row), "Row index cannot be negative.");

        if (column < 0)
            throw new ArgumentOutOfRangeException(nameof(column), "Column index cannot be negative.");

        // Aspose.Cells requires that not both row and column are zero.
        if (row == 0 && column == 0)
            throw new ArgumentException("Row and column cannot both be zero for FreezePanes.");

        // The last two parameters define how many rows/columns are frozen.
        // Using the same values as the freeze position freezes exactly the rows/columns above/left of the cell.
        worksheet.FreezePanes(row, column, row, column);
    }
}