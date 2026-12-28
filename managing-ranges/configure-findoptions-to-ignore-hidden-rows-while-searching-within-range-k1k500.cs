using System;
using Aspose.Cells;

namespace FindOptionsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate column K (index 10) with sample data
                for (int i = 0; i < 10; i++)
                {
                    cells[i, 10].PutValue($"Value{i + 1}");
                }

                // Insert the target text in both a hidden and a visible row
                cells[4, 10].PutValue("FindMe"); // Row 5 (will be hidden)
                cells[6, 10].PutValue("FindMe"); // Row 7 (visible)

                // Hide rows 3 and 5 (zero‑based indexes 2 and 4)
                // Use Row.IsHidden property to hide rows
                cells.Rows[2].IsHidden = true; // Row 3
                cells.Rows[4].IsHidden = true; // Row 5 (contains hidden "FindMe")

                // Search manually in column K (K1:K500) while ignoring hidden rows
                Cell foundCell = null;
                int maxRow = Math.Min(500, cells.MaxDataRow + 1); // ensure we don't exceed actual data
                for (int row = 0; row < maxRow; row++)
                {
                    // Skip hidden rows
                    if (cells.Rows[row].IsHidden)
                        continue;

                    Cell cell = cells[row, 10]; // column K
                    if (cell != null && cell.Type == CellValueType.IsString && cell.StringValue == "FindMe")
                    {
                        foundCell = cell;
                        break;
                    }
                }

                if (foundCell != null)
                {
                    Console.WriteLine($"Found \"FindMe\" at {foundCell.Name} (row {foundCell.Row + 1})");
                }
                else
                {
                    Console.WriteLine("The text \"FindMe\" was not found in the specified range.");
                }

                // Save the workbook for visual verification (optional)
                string outputPath = "FindOptionsDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}