using System;
using Aspose.Cells;

namespace SortColumnAF
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            const string inputPath = "input.xlsx";
            const string outputPath = "sorted.xlsx";

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Get the first worksheet (adjust if needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Column AF -> zero‑based index 31 (A=0, B=1, …, Z=25, AA=26, …, AF=31)
            const int columnAF = 31;

            // Determine the used range
            int maxRow = worksheet.Cells.MaxDataRow;
            int maxColumn = Math.Max(worksheet.Cells.MaxDataColumn, columnAF);

            // Convert numeric strings in column AF to real numbers
            for (int row = 0; row <= maxRow; row++)
            {
                Cell cell = worksheet.Cells[row, columnAF];
                if (cell.Type == CellValueType.IsString)
                {
                    string text = cell.StringValue.Trim();
                    if (double.TryParse(text, out double numericValue))
                    {
                        // Replace the string with a numeric value
                        cell.PutValue(numericValue);
                    }
                }
            }

            // Configure the DataSorter
            DataSorter sorter = workbook.DataSorter;
            sorter.Order1 = SortOrder.Ascending;          // Change to Descending if required
            sorter.Key1 = columnAF;                       // Sort by column AF
            sorter.CaseSensitive = false;                // Case‑insensitive sorting

            // Define the sort area (entire used range)
            CellArea sortArea = new CellArea
            {
                StartRow = 0,
                EndRow = maxRow,
                StartColumn = 0,
                EndColumn = maxColumn
            };

            // Perform the sort
            try
            {
                sorter.Sort(worksheet.Cells, sortArea);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Sorting failed: {ex.Message}");
                return;
            }

            // Save the sorted workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook sorted successfully and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}