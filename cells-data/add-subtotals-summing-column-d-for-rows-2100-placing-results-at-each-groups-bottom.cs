// Title: Add grouped subtotals that sum column D for rows 2‑100 in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# how to create subtotals for a specific column range | C# code to sum column D with group totals between rows 2 and 100 using Aspose.Cells | Using Aspose.Cells Subtotal method to group by column A in .NET | Define CellArea for rows 2‑100 and apply ConsolidationFunction.Sum in Aspose.Cells | Add Excel subtotals programmatically with Aspose.Cells for .NET
// Tags: Aspose.Cells Subtotal method C# | grouped subtotal Excel Aspose.Cells | sum column D using ConsolidationFunction.Sum | CellArea range definition Aspose.Cells | group by column A subtotal example | programmatic Excel subtotals .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSubtotalDemo
{
    // The example loads an existing workbook, creates a CellArea covering rows 2‑100 across all used columns, groups rows by column A, and inserts subtotals that sum the values in column D for each group using the Subtotal method with ConsolidationFunction.Sum, then saves the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Define the range for subtotals (rows 2‑100, all used columns).
                int startRow = 1;               // Excel row 2 (zero‑based index)
                int startColumn = 0;            // Column A
                int totalRows = 99;             // 100 - 2 + 1
                int totalColumns = cells.MaxColumn + 1; // Include all used columns

                // Column to group by (e.g., column A).
                int groupByColumn = 0; // Column A (index 0)

                // Column to subtotal (column D, index 3).
                int subtotalColumn = 3; // Column D

                // Create a CellArea covering the defined range.
                CellArea area = new CellArea
                {
                    StartRow = startRow,
                    StartColumn = startColumn,
                    EndRow = startRow + totalRows - 1,
                    EndColumn = startColumn + totalColumns - 1
                };

                // Apply subtotal: sum column D for each group.
                cells.Subtotal(area, groupByColumn, ConsolidationFunction.Sum, new int[] { subtotalColumn });

                // Save the workbook with subtotals.
                workbook.Save(outputPath);
                Console.WriteLine($"Subtotal added successfully. Output saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
