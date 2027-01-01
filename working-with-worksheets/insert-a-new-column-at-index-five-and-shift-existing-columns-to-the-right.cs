using System;
using System.IO;
using Aspose.Cells;

namespace InsertColumnExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            Workbook workbook = null;

            // Load existing workbook or create a new one if the file does not exist
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error loading workbook \"{inputPath}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "Sheet1";

                // Populate some sample data in the first five columns (A‑E)
                ws.Cells["A1"].PutValue("A");
                ws.Cells["B1"].PutValue("B");
                ws.Cells["C1"].PutValue("C");
                ws.Cells["D1"].PutValue("D");
                ws.Cells["E1"].PutValue("E");
                ws.Cells["A2"].PutValue(1);
                ws.Cells["B2"].PutValue(2);
                ws.Cells["C2"].PutValue(3);
                ws.Cells["D2"].PutValue(4);
                ws.Cells["E2"].PutValue(5);
            }

            // Access the first worksheet (you can modify this to target a specific sheet)
            Worksheet worksheet = workbook.Worksheets[0];

            // Index at which the new column will be inserted (zero‑based). Index 5 corresponds to column "F".
            int insertIndex = 5;

            try
            {
                // Insert a new column at the specified index.
                // This shifts all existing columns at and to the right of the index one position to the right.
                worksheet.Cells.InsertColumn(insertIndex);
                Console.WriteLine($"Inserted a new column at index {insertIndex} (Excel column {CellIndexToName(insertIndex)}).");

                // Optional: add a header to the newly inserted column to demonstrate that it exists.
                worksheet.Cells[0, insertIndex].PutValue("New Column");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error inserting column: {ex.Message}");
                return;
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Converts a zero‑based column index to its Excel column name (e.g., 0 → "A", 27 → "AB").
        /// </summary>
        private static string CellIndexToName(int columnIndex)
        {
            const int letters = 26;
            string name = string.Empty;
            int index = columnIndex;

            while (index >= 0)
            {
                int remainder = index % letters;
                name = (char)('A' + remainder) + name;
                index = (index / letters) - 1;
            }

            return name;
        }
    }
}