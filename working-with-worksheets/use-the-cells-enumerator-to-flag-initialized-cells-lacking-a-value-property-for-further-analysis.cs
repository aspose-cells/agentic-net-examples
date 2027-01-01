using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace CellsEnumeratorFlagging
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects one argument – the path to the input Excel file.
        /// The program enumerates all cells in the first worksheet, identifies cells that are
        /// initialized (have a non‑default style) but do not contain any value, and prints their
        /// addresses to the console and to a text file named "FlaggedCells.txt" in the same folder.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: CellsEnumeratorFlagging.exe <input.xlsx>");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: File not found – {inputPath}");
                    return;
                }

                // Load workbook
                Workbook workbook = new Workbook(inputPath);
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: Workbook contains no worksheets.");
                    return;
                }

                // Work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Use the enumerator provided by Cells (implements IEnumerable)
                IEnumerator cellEnumerator = cells.GetEnumerator();

                List<string> flaggedAddresses = new List<string>();

                while (cellEnumerator.MoveNext())
                {
                    // The enumerator returns objects of type Cell
                    Cell cell = cellEnumerator.Current as Cell;
                    if (cell == null)
                        continue;

                    // Determine if the cell is "initialized". For this example we treat a cell as initialized
                    // if it has a style that differs from the default style (i.e., any non‑default formatting)
                    // or if it has a comment. This can be adjusted based on specific requirements.
                    bool hasNonDefaultStyle = !cell.GetStyle().Equals(new Style());

                    // Check if the cell contains a value. Cell.Value returns null for empty cells.
                    bool hasNoValue = cell.Value == null && string.IsNullOrEmpty(cell.Formula);

                    if (hasNonDefaultStyle && hasNoValue)
                    {
                        // Flag the cell – store its address (e.g., "B5")
                        flaggedAddresses.Add(cell.Name);
                    }
                }

                // Output results
                if (flaggedAddresses.Count == 0)
                {
                    Console.WriteLine("No initialized cells without a value were found.");
                }
                else
                {
                    Console.WriteLine("Initialized cells lacking a value:");
                    foreach (string address in flaggedAddresses)
                    {
                        Console.WriteLine(address);
                    }

                    // Write to a text file in the same directory as the input file
                    string outputPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory,
                                                    "FlaggedCells.txt");
                    File.WriteAllLines(outputPath, flaggedAddresses);
                    Console.WriteLine($"Flagged cell addresses have been written to: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}