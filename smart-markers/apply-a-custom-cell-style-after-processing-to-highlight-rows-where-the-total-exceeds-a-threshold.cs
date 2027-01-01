// Title: Highlight Excel rows with a yellow background when column C total exceeds a threshold using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# highlight entire row based on numeric value in a column | How to apply a custom style to rows where a calculated total is greater than 1000 in Aspose.Cells | Programmatically set background color for rows exceeding a threshold after formula calculation in .NET | Iterate rows and apply style after calling CalculateFormula with Aspose.Cells | Create and use a solid yellow style for rows in an Excel workbook using Aspose.Cells
// Tags: apply custom style to rows Aspose.Cells | highlight rows based on cell value .NET | calculate formulas before styling Aspose.Cells | solid yellow background style Excel C# | conditional row formatting using Aspose.Cells API

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

// The example loads an XLSX workbook, recalculates all formulas, then scans each data row to read the numeric total in column C. If the total exceeds the defined threshold (e.g., 1000), it creates a solid yellow style and applies it to the entire row, finally saving the modified workbook.
class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output workbooks.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Define the threshold that determines which rows will be highlighted.
        double threshold = 1000.0;

        // Verify that the input file exists before attempting to load it.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Calculate all formulas so that totals are up‑to‑date.
            workbook.CalculateFormula();

            // Assume that the total for each row is stored in column C (zero‑based index 2)
            // and that data starts from row 2 (zero‑based index 1).
            int firstDataRow = 1;          // Row index where data begins.
            int totalColumnIndex = 2;      // Column index that holds the total.

            // Create a custom style that will be applied to rows exceeding the threshold.
            Style highlightStyle = workbook.CreateStyle();
            highlightStyle.ForegroundColor = Color.Yellow;
            highlightStyle.Pattern = BackgroundType.Solid;

            // Determine the last row and column that contain data.
            int lastRow = cells.MaxDataRow;
            int lastColumn = cells.MaxDataColumn;

            // Iterate through each data row, examine the total, and apply the style if needed.
            for (int row = firstDataRow; row <= lastRow; row++)
            {
                Cell totalCell = cells[row, totalColumnIndex];

                // Skip empty cells.
                if (totalCell == null || totalCell.Type == CellValueType.IsNull)
                    continue;

                // Retrieve the numeric value of the total cell.
                double totalValue;
                bool isNumeric = false;

                if (totalCell.Type == CellValueType.IsNumeric)
                {
                    totalValue = totalCell.DoubleValue;
                    isNumeric = true;
                }
                else
                {
                    // Non‑numeric totals are ignored.
                    continue;
                }

                // If the total exceeds the threshold, apply the highlight style to the entire row.
                if (isNumeric && totalValue > threshold)
                {
                    // Create a range that spans the whole row from column A to the last used column.
                    Aspose.Cells.Range rowRange = cells.CreateRange(row, 0, 1, lastColumn + 1);
                    rowRange.SetStyle(highlightStyle);
                }
            }

            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Processing complete. Highlighted rows saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Report any errors without suppressing them.
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
