// Title: Read numeric values from an Excel workbook using Aspose.Cells and store them in a pre‑allocated List<double> (C#)
// Common Searches: how to read only numeric cells from an Excel file with Aspose.Cells in C# | C# Aspose.Cells extract double values into a List<double> | high‑performance numeric cell extraction from large Excel workbook using Aspose.Cells | preallocate collection for Excel numeric data in C# Aspose.Cells | iterate all worksheets and cells to collect numeric values Aspose.Cells C#
// Tags: Aspose.Cells numeric cell extraction C# | read double values from Excel Aspose.Cells | pre‑sized List<double> for Excel numeric data | high‑performance worksheet cell iteration Aspose.Cells | collect numeric cell values in memory C#

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace LightCellsNumericReader
{
    // The program accepts an Excel file path, loads the workbook with Aspose.Cells, iterates through every worksheet and cell, checks for CellValueType.IsNumeric, adds each numeric cell’s DoubleValue to a pre‑allocated List<double> (initial capacity 100,000), then prints the total count and a preview of the first values, handling missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect the first argument to be the path of the workbook to read.
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: LightCellsNumericReader <input-file.xlsx>");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found - {inputPath}");
                return;
            }

            // Pre‑allocate a list with a reasonable capacity to minimise reallocations.
            const int initialCapacity = 100_000;
            List<double> numericValues = new List<double>(initialCapacity);

            try
            {
                // Load the workbook normally (LightCellsDataProvider is not available in this version).
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets, rows and cells to collect numeric values.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    foreach (Cell cell in cells)
                    {
                        if (cell.Type == CellValueType.IsNumeric)
                        {
                            numericValues.Add(cell.DoubleValue);
                        }
                    }
                }

                // Output results.
                Console.WriteLine($"Finished reading workbook: {Path.GetFileName(inputPath)}");
                Console.WriteLine($"Total numeric cells collected: {numericValues.Count}");

                int previewCount = Math.Min(10, numericValues.Count);
                if (previewCount > 0)
                {
                    Console.WriteLine("First few numeric values:");
                    for (int i = 0; i < previewCount; i++)
                    {
                        Console.WriteLine($"  [{i}] = {numericValues[i]}");
                    }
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
