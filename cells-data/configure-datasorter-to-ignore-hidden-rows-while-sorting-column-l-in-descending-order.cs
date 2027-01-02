using System;
using System.IO;
using Aspose.Cells;

namespace DataSorterExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            string inputPath = "input.xlsx";
            string outputPath = "sorted_output.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: '{inputPath}'.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Configure the DataSorter.
                DataSorter sorter = workbook.DataSorter;

                // 1. Set the sort key to column L (zero‑based index 11).
                sorter.Key1 = 11; // Column L

                // 2. Sort in descending order.
                sorter.Order1 = SortOrder.Descending;

                // Note: The DataSorter class in the current Aspose.Cells version does not expose
                // an IgnoreHiddenRows property. Hidden rows will be included in the sort.
                // If ignoring hidden rows is required, additional logic must be implemented
                // to filter them out before sorting.

                // Define the range to be sorted (entire used range of the worksheet).
                CellArea sortArea = new CellArea
                {
                    StartRow = 0,
                    StartColumn = 0,
                    EndRow = cells.MaxDataRow,
                    EndColumn = cells.MaxDataColumn
                };

                // Perform the sort.
                sorter.Sort(cells, sortArea);

                // Save the sorted workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Sorting completed successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while sorting the worksheet:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}