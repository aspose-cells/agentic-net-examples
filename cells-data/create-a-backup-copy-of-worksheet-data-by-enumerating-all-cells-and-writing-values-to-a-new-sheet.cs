using System;
using System.IO;
using Aspose.Cells;

namespace BackupWorksheetExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the input file
                Workbook workbook = new Workbook(inputPath);

                // Choose the worksheet to back up (first worksheet by default)
                Worksheet sourceSheet = workbook.Worksheets[0];
                Console.WriteLine($"Backing up worksheet \"{sourceSheet.Name}\".");

                // Add a new worksheet for the backup
                int backupIndex = workbook.Worksheets.Add();
                Worksheet backupSheet = workbook.Worksheets[backupIndex];
                backupSheet.Name = sourceSheet.Name + "_Backup";

                // Enumerate all cells that contain data in the source sheet
                int maxRow = sourceSheet.Cells.MaxDataRow;
                int maxCol = sourceSheet.Cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell srcCell = sourceSheet.Cells[row, col];

                        // Skip cells that are truly empty
                        if (srcCell == null || srcCell.Type == CellValueType.IsNull)
                            continue;

                        Cell destCell = backupSheet.Cells[row, col];

                        // Preserve formulas if present; otherwise copy the value
                        if (!string.IsNullOrEmpty(srcCell.Formula))
                        {
                            destCell.Formula = srcCell.Formula;
                        }
                        else
                        {
                            destCell.PutValue(srcCell.Value);
                        }

                        // Optionally copy the style (uncomment if needed)
                        // destCell.SetStyle(srcCell.GetStyle());
                    }
                }

                // Save the workbook with the backup sheet
                workbook.Save(outputPath);
                Console.WriteLine($"Backup completed successfully. File saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}