using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace MergedCellConcatenation
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input file path
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Create (or reuse) a summary worksheet
                Worksheet summarySheet = workbook.Worksheets[workbook.Worksheets.Add()];
                summarySheet.Name = "Summary";

                // Header for the summary sheet
                summarySheet.Cells[0, 0].PutValue("Source Sheet");
                summarySheet.Cells[0, 1].PutValue("Merged Range");
                summarySheet.Cells[0, 2].PutValue("Concatenated Text");
                int summaryRow = 1; // start writing after header

                // Iterate through all worksheets except the summary sheet
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (ws.Name.Equals("Summary", StringComparison.OrdinalIgnoreCase))
                        continue; // skip the summary sheet itself

                    Cells cells = ws.Cells;

                    // Determine the used range limits
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // Scan each cell for the start of a merged region
                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Process only if the cell participates in a merged region
                            if (cell.IsMerged)
                            {
                                // Get the full merged range for this cell
                                Aspose.Cells.Range mergedRange = cell.GetMergedRange();

                                // Ensure we handle each merged block only once (top‑left cell)
                                if (mergedRange.FirstRow == row && mergedRange.FirstColumn == col)
                                {
                                    // Build concatenated string from all cells inside the merged block
                                    StringBuilder concatenated = new StringBuilder();

                                    int endRow = mergedRange.FirstRow + mergedRange.RowCount - 1;
                                    int endCol = mergedRange.FirstColumn + mergedRange.ColumnCount - 1;

                                    for (int r = mergedRange.FirstRow; r <= endRow; r++)
                                    {
                                        for (int c = mergedRange.FirstColumn; c <= endCol; c++)
                                        {
                                            string cellText = cells[r, c].StringValue;
                                            if (!string.IsNullOrEmpty(cellText))
                                            {
                                                if (concatenated.Length > 0)
                                                    concatenated.Append(" "); // separator between cell values
                                                concatenated.Append(cellText);
                                            }
                                        }
                                    }

                                    // Write the result into the summary sheet
                                    summarySheet.Cells[summaryRow, 0].PutValue(ws.Name);
                                    summarySheet.Cells[summaryRow, 1].PutValue(mergedRange.RefersTo);
                                    summarySheet.Cells[summaryRow, 2].PutValue(concatenated.ToString());
                                    summaryRow++;
                                }
                            }
                        }
                    }
                }

                // Save the workbook with the new summary sheet
                string outputPath = "output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. Summary written to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}