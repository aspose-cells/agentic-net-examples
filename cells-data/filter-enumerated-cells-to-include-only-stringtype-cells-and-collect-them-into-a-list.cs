using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace FilterStringCellsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Change as needed.
            const string inputPath = "input.xlsx";

            Workbook workbook = null;

            try
            {
                // Try to load an existing workbook; if it does not exist, create a sample one.
                if (System.IO.File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    Console.WriteLine($"File \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading or creating workbook: {ex.Message}");
                return;
            }

            // Get the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // List to hold string values from cells.
            List<string> stringValues = new List<string>();

            // Determine the used range.
            int maxRow = cells.MaxDataRow;
            int maxCol = cells.MaxDataColumn;

            // Iterate through each cell in the used range.
            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = cells[row, col];
                    if (cell == null)
                        continue;

                    // Filter: include only cells whose type is string.
                    if (cell.Type == CellValueType.IsString)
                    {
                        stringValues.Add(cell.StringValue);
                    }
                }
            }

            // Output results.
            Console.WriteLine();
            Console.WriteLine($"Total cells examined: {(maxRow + 1) * (maxCol + 1)}");
            Console.WriteLine($"String‑type cells found: {stringValues.Count}");
            Console.WriteLine("Collected string values:");
            foreach (string val in stringValues)
            {
                Console.WriteLine($"- {val}");
            }
        }

        /// <summary>
        /// Creates a sample workbook with mixed data types for demonstration purposes.
        /// </summary>
        /// <returns>A Workbook instance containing sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells c = ws.Cells;

            // Header row
            c["A1"].PutValue("Name");
            c["B1"].PutValue("Quantity");
            c["C1"].PutValue("Price");
            c["D1"].PutValue("Notes");

            // Data rows
            c["A2"].PutValue("Apple");
            c["B2"].PutValue(10);
            c["C2"].PutValue(0.5);
            c["D2"].PutValue("Fresh");

            c["A3"].PutValue("Banana");
            c["B3"].PutValue(20);
            c["C3"].PutValue(0.3);
            c["D3"].PutValue("Ripe");

            c["A4"].PutValue("Cherry");
            c["B4"].PutValue(15);
            c["C4"].PutValue(1.2);
            c["D4"].PutValue("Seasonal");

            // Some non‑string cells
            c["A5"].PutValue(12345);          // numeric
            c["B5"].Formula = "=SUM(B2:B4)"; // formula

            return wb;
        }
    }
}