// Title: Highlight “Pending” cells with yellow fill in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells highlight cells that contain the text Pending | apply yellow background to specific string values in Excel using Aspose.Cells | search for cells with exact text 'Pending' and change style in .NET | iterate through used range and set cell style with Aspose.Cells C# example | conditionally format cells based on string value using Aspose.Cells
// Tags: highlight cells by string value Aspose.Cells | set cell background color C# Aspose.Cells | search used range for specific text Aspose.Cells | apply solid yellow fill to Excel cells .NET | conditional styling based on cell text Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace HighlightPendingCells
{
    // The example loads an XLSX workbook with Aspose.Cells, iterates over every worksheet's used range, finds cells whose trimmed string value equals "Pending" (case‑insensitive), applies a solid yellow background style to those cells, and saves the updated workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output_highlighted.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(inputPath))
                {
                    // Iterate through all worksheets
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        Cells cells = sheet.Cells;

                        // Get the used range of the worksheet (Aspose.Cells.Range)
                        var usedRange = cells.MaxDisplayRange;

                        // Determine start and end indices
                        int startRow = usedRange.FirstRow;
                        int endRow = usedRange.FirstRow + usedRange.RowCount - 1;
                        int startCol = usedRange.FirstColumn;
                        int endCol = usedRange.FirstColumn + usedRange.ColumnCount - 1;

                        // Loop through each cell in the used range
                        for (int row = startRow; row <= endRow; row++)
                        {
                            for (int col = startCol; col <= endCol; col++)
                            {
                                Cell cell = cells[row, col];

                                // Check if the cell contains the exact text "Pending"
                                // Trim spaces and compare case‑insensitively
                                if (cell.Type == CellValueType.IsString &&
                                    string.Equals(cell.StringValue?.Trim(), "Pending", StringComparison.OrdinalIgnoreCase))
                                {
                                    // Modify the cell style to have a yellow background
                                    Style style = cell.GetStyle();
                                    style.ForegroundColor = Color.Yellow;
                                    style.Pattern = BackgroundType.Solid;
                                    cell.SetStyle(style);
                                }
                            }
                        }
                    }

                    // Save the modified workbook
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Successfully highlighted \"Pending\" cells and saved to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
