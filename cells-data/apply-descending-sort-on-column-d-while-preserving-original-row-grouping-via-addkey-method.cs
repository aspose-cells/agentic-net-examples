// Title: Sort column D in descending order with Aspose.Cells DataSorter in C#
// Common Searches: how to sort a specific column descending using Aspose.Cells in C# | Aspose.Cells C# example for sorting column D in Excel | C# DataSorter sort by column index 3 descending Aspose.Cells | sorting an Excel worksheet range while keeping the header row using Aspose.Cells | Aspose.Cells .NET code to sort Excel data by a numeric column
// Tags: Aspose.Cells DataSorter descending column | C# sort Excel column with Aspose.Cells | DataSorter sort by column index | Aspose.Cells sort worksheet range | Excel descending sort using Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSortExample
{
    // The program loads or creates an Excel workbook, defines a CellArea covering the used range, configures the workbook's DataSorter to sort column D (zero‑based index 3) in descending order, executes the sort, and saves the sorted workbook to an output file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            // Load existing workbook if it exists; otherwise create a sample workbook.
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load \"{inputPath}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a sample workbook with data in columns A‑D.
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Group");
                cells["B1"].PutValue("Item");
                cells["C1"].PutValue("Quantity");
                cells["D1"].PutValue("Score"); // Column D – the column we will sort

                // Sample data (grouped by column A)
                string[,] data = new string[,]
                {
                    { "G1", "Apple",  "10", "85" },
                    { "G1", "Banana", "15", "92" },
                    { "G1", "Cherry", "8",  "78" },
                    { "G2", "Dog",    "5",  "88" },
                    { "G2", "Elephant","12","81" },
                    { "G2", "Frog",   "7",  "95" },
                    { "G3", "Guitar", "3",  "73" },
                    { "G3", "Harp",   "4",  "69" },
                    { "G3", "Ivory",  "2",  "84" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // data starts at row 2
                    cells[$"A{row}"].PutValue(data[i, 0]);
                    cells[$"B{row}"].PutValue(data[i, 1]);
                    cells[$"C{row}"].PutValue(int.Parse(data[i, 2]));
                    cells[$"D{row}"].PutValue(int.Parse(data[i, 3]));
                }

                Console.WriteLine("Created sample workbook because input file was not found.");
            }

            // Get the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];
            Cells worksheetCells = worksheet.Cells;

            // Determine the used range of the worksheet.
            int maxRow = worksheetCells.MaxDataRow;
            int maxColumn = worksheetCells.MaxDataColumn;

            // Define the area to be sorted (including header row).
            CellArea sortArea = new CellArea
            {
                StartRow = 0,          // Header row
                EndRow = maxRow,
                StartColumn = 0,
                EndColumn = maxColumn
            };

            // Configure the DataSorter.
            DataSorter sorter = workbook.DataSorter;

            // Set sorting key: column D (zero‑based index 3) descending.
            sorter.Key1 = 3;                     // Column D
            sorter.Order1 = SortOrder.Descending;

            // Perform the sort.
            try
            {
                sorter.Sort(worksheetCells, sortArea);
                Console.WriteLine("Sorting completed successfully (Column D descending).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during sorting: {ex.Message}");
                return;
            }

            // Save the result.
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sorted workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
