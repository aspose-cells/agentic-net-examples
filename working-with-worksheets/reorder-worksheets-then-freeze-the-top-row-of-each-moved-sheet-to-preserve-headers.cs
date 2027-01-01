using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace WorksheetReorderAndFreeze
{
    class Program
    {
        /// <summary>
        /// Reorders worksheets in a workbook according to a user‑provided order and freezes the top row
        /// of each worksheet to keep header rows visible.
        /// 
        /// Usage:
        ///   WorksheetReorderAndFreeze.exe <inputFilePath> <outputFilePath> [<commaSeparatedSheetNames>]
        /// 
        ///   <inputFilePath>   Path to the source Excel file.
        ///   <outputFilePath>  Path where the modified workbook will be saved.
        ///   <commaSeparatedSheetNames>
        ///                     Optional. Desired order of worksheets, expressed as a comma‑separated list
        ///                     of existing sheet names. Sheets not listed will retain their relative order
        ///                     after the listed ones.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args == null || args.Length < 2)
                {
                    Console.WriteLine("Error: Insufficient arguments.");
                    Console.WriteLine("Expected: <inputFilePath> <outputFilePath> [<commaSeparatedSheetNames>]");
                    return;
                }

                string inputPath = args[0];
                string outputPath = args[1];
                string orderArgument = args.Length >= 3 ? args[2] : null;

                // Verify input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                    return;
                }

                // Load the workbook
                using (Workbook workbook = new Workbook(inputPath))
                {
                    WorksheetCollection sheets = workbook.Worksheets;

                    // If a custom order is supplied, reorder accordingly
                    if (!string.IsNullOrWhiteSpace(orderArgument))
                    {
                        string[] desiredOrder = orderArgument
                            .Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                            .Select(name => name.Trim())
                            .ToArray();

                        // Validate that each requested sheet name exists
                        foreach (string sheetName in desiredOrder)
                        {
                            if (sheets[sheetName] == null)
                            {
                                Console.WriteLine($"Error: Worksheet named '{sheetName}' does not exist in the workbook.");
                                return;
                            }
                        }

                        // Move each requested sheet to its target index (starting at 0)
                        for (int targetIndex = 0; targetIndex < desiredOrder.Length; targetIndex++)
                        {
                            Worksheet ws = sheets[desiredOrder[targetIndex]];
                            // MoveTo will shift other sheets automatically
                            ws.MoveTo(targetIndex);
                        }
                    }

                    // Freeze the top row of every worksheet
                    foreach (Worksheet ws in sheets)
                    {
                        // FreezePanes(row, column, freezedRows, freezedColumns)
                        // Row and column are zero‑based indexes of the cell where the freeze starts.
                        // To freeze only the first row, start at row index 1 (cell A2) and freeze 1 row.
                        ws.FreezePanes(1, 0, 1, 0);
                    }

                    // Save the modified workbook
                    workbook.Save(outputPath);
                }

                Console.WriteLine($"Workbook successfully processed and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}