using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetFormattingFlagger
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine the input workbook path
                string workbookPath = string.Empty;
                if (args.Length > 0 && File.Exists(args[0]))
                {
                    workbookPath = args[0];
                }
                else
                {
                    Console.Write("Enter the full path to the Excel workbook: ");
                    workbookPath = Console.ReadLine();

                    if (string.IsNullOrWhiteSpace(workbookPath) || !File.Exists(workbookPath))
                    {
                        Console.WriteLine("Invalid file path. Exiting.");
                        return;
                    }
                }

                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook: {Path.GetFileName(workbookPath)}");
                Console.WriteLine();

                bool anyFlagged = false;

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Retrieve the maximum data row and column indices (zero‑based)
                    int maxDataRow = sheet.Cells.MaxDataRow;
                    int maxDataColumn = sheet.Cells.MaxDataColumn;

                    // If MaxDataRow is greater than 0, there is at least one row that Aspose.Cells thinks contains data
                    if (maxDataRow > 0)
                    {
                        bool hasActualValue = false;

                        // Scan the range that Aspose.Cells reports as containing data
                        for (int row = 0; row <= maxDataRow && !hasActualValue; row++)
                        {
                            for (int col = 0; col <= maxDataColumn && !hasActualValue; col++)
                            {
                                Cell cell = sheet.Cells[row, col];

                                // Consider a cell to have a value if its Value property is not null
                                if (cell.Value != null)
                                {
                                    hasActualValue = true;
                                }
                            }
                        }

                        // If no cell actually holds a value, flag the worksheet
                        if (!hasActualValue)
                        {
                            anyFlagged = true;
                            Console.WriteLine($"[Formatting‑Only] Worksheet \"{sheet.Name}\" (Index {sheet.Index})");
                        }
                    }
                }

                if (!anyFlagged)
                {
                    Console.WriteLine("No worksheets were found that contain only formatting without actual data.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}