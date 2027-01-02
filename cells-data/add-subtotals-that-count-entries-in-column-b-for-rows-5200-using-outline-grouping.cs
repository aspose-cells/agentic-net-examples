using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSubtotalExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks.
            string inputPath = Path.Combine(Environment.CurrentDirectory, "input.xlsx");
            string outputPath = Path.Combine(Environment.CurrentDirectory, "output.xlsx");

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a new one with sample data.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Data";

                    // Header.
                    sheet.Cells[0, 0].PutValue("ID");
                    sheet.Cells[0, 1].PutValue("Category");
                    sheet.Cells[0, 2].PutValue("Value");

                    // Populate rows 5‑200 (indices 4‑199).
                    Random rnd = new Random();
                    for (int row = 4; row <= 199; row++)
                    {
                        sheet.Cells[row, 0].PutValue(row - 3); // ID
                        string category = (rnd.Next(3) == 0) ? "A" :
                                          (rnd.Next(2) == 0) ? "B" : "C";
                        sheet.Cells[row, 1].PutValue(category);
                        sheet.Cells[row, 2].PutValue(rnd.Next(1000));
                    }

                    Console.WriteLine("Created a new workbook with sample data.");
                }

                // Work with the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the range for subtotal: rows 5‑200 (zero‑based 4‑199).
                int startRow = 4;   // Row 5
                int endRow = 199;   // Row 200
                int columnIndex = 1; // Column B (zero‑based)

                // Create a CellArea covering the data range.
                CellArea area = CellArea.CreateCellArea(startRow, 0, endRow, 2);

                // Apply subtotal that counts entries in column B, with outline grouping.
                // Parameters: area, groupByColumn, function, subtotalColumns, summaryBelowData, outlineGroup, addSubtotal
                worksheet.Cells.Subtotal(
                    area,
                    columnIndex,
                    ConsolidationFunction.Count,
                    new int[] { columnIndex },
                    true,   // summary rows placed below data
                    true,   // use outline grouping
                    true    // add subtotal rows
                );

                // Save the workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Subtotal added and workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}