// Title: Create a count subtotal for rows 5‑200 in column B with outline grouping using Aspose.Cells for .NET (C#)
// Common Searches: how to add a count subtotal for column B rows 5 to 200 using Aspose.Cells in C# | Aspose.Cells Subtotal method example with outline grouping in .NET | C# code to define a CellArea for subtotal calculation in Excel with Aspose.Cells | generate Excel subtotal count for a specific column range using Aspose.Cells | apply outline grouping and subtotal to an existing workbook with Aspose.Cells
// Tags: Aspose.Cells count subtotal API | CellArea range definition for subtotal | C# Excel subtotal generation with Aspose.Cells | grouped subtotal using outline flag | column B entry count subtotal Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSubtotalExample
{
    // The sample loads or creates a workbook, fills column B rows 5‑200 with incremental values, defines a CellArea covering that range, and uses the Aspose.Cells Subtotal method with the Count function and outline grouping enabled to insert a subtotal row. The workbook is then saved as a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files.
            string inputPath = "input.xlsx";
            string outputPath = "output_with_subtotal.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a new one with sample data.
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a new workbook with sample data...");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Populate sample data in column B (index 1) for rows 5‑200 (zero‑based 4‑199).
                    for (int row = 4; row < 200; row++)
                    {
                        ws.Cells[row, 1].PutValue(row - 3); // Incremental numbers starting at 1.
                    }
                }

                // Ensure workbook was created/loaded.
                if (workbook == null)
                {
                    throw new InvalidOperationException("Failed to create or load the workbook.");
                }

                // Get the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the range for subtotal (rows 5‑200 => zero‑based 4‑199) and the column to group by (B => index 1).
                int startRow = 4;   // Excel row 5 (zero‑based)
                int endRow = 199;   // Excel row 200 (zero‑based)
                int columnIndex = 1; // Column B (zero‑based)

                // Create a CellArea covering the target range (only column B in this case).
                CellArea area = new CellArea
                {
                    StartRow = startRow,
                    EndRow = endRow,
                    StartColumn = columnIndex,
                    EndColumn = columnIndex
                };

                // Specify which columns should have subtotals calculated (column B).
                int[] subtotalColumns = new int[] { columnIndex };

                // Add a subtotal that counts the entries in column B.
                // Parameters: area, groupByColumn, function, subtotalColumns, replaceExisting, summaryBelowData, useOutline
                worksheet.Cells.Subtotal(area, columnIndex, ConsolidationFunction.Count, subtotalColumns, true, true, true);

                // Save the workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
