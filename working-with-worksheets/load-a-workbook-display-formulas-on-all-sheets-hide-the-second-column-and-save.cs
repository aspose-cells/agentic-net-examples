using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            // Load the workbook if the file exists; otherwise create a new one
            try
            {
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");
                }
                else
                {
                    workbook = new Workbook(); // creates a default workbook with one worksheet
                    Console.WriteLine($"Input file \"{inputPath}\" not found. A new workbook has been created.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading or creating workbook: {ex.Message}");
                return;
            }

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Console.WriteLine($"\n--- Worksheet: {sheet.Name} ---");

                Cells cells = sheet.Cells;

                // Determine the used range
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                // Display formulas for all cells that contain a formula
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell.IsFormula)
                        {
                            Console.WriteLine($"Cell {cell.Name}: Formula = \"{cell.Formula}\"");
                        }
                    }
                }

                // Hide the second column (index 1, zero‑based)
                try
                {
                    // Cells.HideColumn hides the column; no width parameter is required.
                    cells.HideColumn(1);
                    Console.WriteLine("Second column (B) hidden.");
                }
                catch (Exception hideEx)
                {
                    Console.WriteLine($"Failed to hide column B: {hideEx.Message}");
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved as \"{outputPath}\".");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine($"Error saving workbook: {saveEx.Message}");
            }
        }
    }
}