using System;
using Aspose.Cells;

namespace EnableWorksheetFilterArrows
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // If the input file does not exist, a new workbook with sample data will be created.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                if (System.IO.File.Exists(inputPath))
                {
                    // Load existing workbook.
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook with sample data.
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Sample header row.
                    ws.Cells["A1"].PutValue("Product");
                    ws.Cells["B1"].PutValue("Category");
                    ws.Cells["C1"].PutValue("Price");

                    // Sample data rows.
                    ws.Cells["A2"].PutValue("Laptop");
                    ws.Cells["B2"].PutValue("Electronics");
                    ws.Cells["C2"].PutValue(1200);

                    ws.Cells["A3"].PutValue("Shirt");
                    ws.Cells["B3"].PutValue("Clothing");
                    ws.Cells["C3"].PutValue(45);

                    ws.Cells["A4"].PutValue("Phone");
                    ws.Cells["B4"].PutValue("Electronics");
                    ws.Cells["C4"].PutValue(800);

                    ws.Cells["A5"].PutValue("Pants");
                    ws.Cells["B5"].PutValue("Clothing");
                    ws.Cells["C5"].PutValue(60);

                    Console.WriteLine("Created a new workbook with sample data.");
                }

                // Get the first worksheet (or you can select by name/index as needed).
                Worksheet worksheet = workbook.Worksheets[0];

                // Determine the used range to set the AutoFilter correctly.
                // The header row is assumed to be the first row (row index 0).
                // Find the last column with data in the header row.
                int lastColumn = worksheet.Cells.MaxColumn;
                // Build the address string for the filter range, e.g., "A1:C5".
                string filterRange = $"A1:{CellIndexToName(0, lastColumn)}{worksheet.Cells.MaxRow + 1}";

                // Apply the AutoFilter to the determined range.
                worksheet.AutoFilter.Range = filterRange;
                // Refresh to ensure the filter arrows are displayed.
                worksheet.AutoFilter.Refresh();

                Console.WriteLine($"AutoFilter applied to range \"{filterRange}\".");

                // Save the workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with filter arrows enabled to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any errors; do not hide failures.
                Console.Error.WriteLine("An error occurred while enabling filter arrows:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Converts zero‑based row and column indices to an Excel cell name (e.g., (0,0) => "A1").
        /// </summary>
        private static string CellIndexToName(int rowIndex, int columnIndex)
        {
            // Convert column index to letters.
            string columnName = "";
            int dividend = columnIndex + 1;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                dividend = (dividend - modulo) / 26;
            }

            // Convert row index to 1‑based row number.
            int rowNumber = rowIndex + 1;
            return $"{columnName}{rowNumber}";
        }
    }
}