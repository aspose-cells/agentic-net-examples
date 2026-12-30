using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace TableTotalsAdder
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: TableTotalsAdder.exe <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1
                ? args[1]
                : Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(),
                    Path.GetFileNameWithoutExtension(inputPath) + "_WithTotals.xlsx");

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all tables (ListObjects) on the worksheet
                    foreach (ListObject table in sheet.ListObjects)
                    {
                        try
                        {
                            // Skip tables that already have a totals row
                            if (table.ShowTotals)
                            {
                                Console.WriteLine($"Table \"{table.DisplayName}\" on sheet \"{sheet.Name}\" already has a totals row.");
                                continue;
                            }

                            Console.WriteLine($"Adding totals row to table \"{table.DisplayName}\" on sheet \"{sheet.Name}\".");

                            // Determine the data range (excluding header and future totals row)
                            int dataStartRow = table.StartRow + 1; // first data row (header is at StartRow)
                            int dataEndRow = table.EndRow;        // last data row before totals are added

                            // Enable the totals row
                            table.ShowTotals = true;

                            // Row index of the newly added totals row
                            int totalsRowIndex = table.EndRow + 1;

                            // Add a SUM formula for each column in the totals row
                            for (int i = 0; i < table.ListColumns.Count; i++)
                            {
                                int colIndex = table.StartColumn + i;

                                // Build the range string for this column (e.g., B2:B10)
                                string startCell = CellsHelper.CellIndexToName(dataStartRow, colIndex);
                                string endCell = CellsHelper.CellIndexToName(dataEndRow, colIndex);
                                string sumFormula = $"=SUM({startCell}:{endCell})";

                                // Assign the formula to the totals row cell
                                sheet.Cells[totalsRowIndex, colIndex].Formula = sumFormula;
                            }
                        }
                        catch (Exception exTable)
                        {
                            Console.WriteLine($"Error processing table on sheet \"{sheet.Name}\": {exTable.Message}");
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with totals rows added: \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}