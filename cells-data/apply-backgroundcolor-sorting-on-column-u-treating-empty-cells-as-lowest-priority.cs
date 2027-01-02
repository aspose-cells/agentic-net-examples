using System;
using System.Drawing;
using Aspose.Cells;

namespace BackgroundColorSortExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Determine the used range of the worksheet
                int startRow = 0; // assuming the first row (including possible header)
                int endRow = worksheet.Cells.MaxDataRow;
                int startColumn = 0;
                int endColumn = worksheet.Cells.MaxDataColumn;

                // Define the area that will be sorted (entire used range)
                CellArea sortArea = new CellArea
                {
                    StartRow = startRow,
                    EndRow = endRow,
                    StartColumn = startColumn,
                    EndColumn = endColumn
                };

                // Column U is the 21st column (zero‑based index = 20)
                const int columnUIndex = 20;

                // Configure the DataSorter:
                //   - Sort by cell background color (SortOnType.CellColor)
                //   - Ascending order so that cells with a fill color appear before empty cells
                //   - Empty cells (no fill) are treated as the lowest priority because they have no color.
                //   - No custom color is supplied; Aspose.Cells treats cells without fill as the smallest value.
                workbook.DataSorter.Clear(); // Ensure no previous keys interfere
                workbook.DataSorter.AddKey(columnUIndex, SortOnType.CellColor, SortOrder.Ascending, null);

                // Perform the sort on the defined area
                workbook.DataSorter.Sort(worksheet.Cells, sortArea);

                // Save the sorted workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Sorting completed successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while sorting the workbook:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}