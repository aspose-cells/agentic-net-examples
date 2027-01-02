using System;
using System.Drawing;
using Aspose.Cells;

namespace HighlightPendingCells
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1 || args.Length > 2)
            {
                Console.WriteLine("Usage: HighlightPendingCells <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length == 2 ? args[1] : "Highlighted_" + System.IO.Path.GetFileName(inputPath);

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Define the highlight style (yellow fill)
                Style highlightStyle = workbook.CreateStyle();
                highlightStyle.ForegroundColor = Color.Yellow;
                highlightStyle.Pattern = BackgroundType.Solid;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to limit iteration
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Check if the cell contains the exact text "Pending"
                            if (cell.Type == CellValueType.IsString && 
                                string.Equals(cell.StringValue, "Pending", StringComparison.OrdinalIgnoreCase))
                            {
                                // Apply the highlight style
                                cell.SetStyle(highlightStyle);
                            }
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Processing complete. Highlighted file saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}