using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSortExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file '{inputPath}' not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Determine the used range of the worksheet
                int maxRow = cells.MaxDataRow;      // zero‑based index of the last row with data
                int maxCol = cells.MaxDataColumn;   // zero‑based index of the last column with data

                // Define the area to be sorted (including header row if present)
                CellArea sortArea = new CellArea
                {
                    StartRow = 0,
                    EndRow = maxRow,
                    StartColumn = 0,
                    EndColumn = maxCol
                };

                // Configure the DataSorter
                DataSorter sorter = workbook.DataSorter;
                sorter.Clear(); // Clear any previous sort settings (optional but safe)

                // Add a key for column D (zero‑based index 3) – descending order, sorting by cell values
                sorter.AddKey(3, SortOnType.Value, SortOrder.Descending, null);

                // Perform the sort on the defined area
                sorter.Sort(cells, sortArea);

                // Save the sorted workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Sorting completed successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.WriteLine("An error occurred while sorting the worksheet:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}