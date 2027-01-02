using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsDataSorterStableDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Header row
                worksheet.Cells["A1"].PutValue("Name");
                worksheet.Cells["B1"].PutValue("Age");
                worksheet.Cells["C1"].PutValue("Score");

                // Data rows
                worksheet.Cells["A2"].PutValue("John");
                worksheet.Cells["B2"].PutValue(25);
                worksheet.Cells["C2"].PutValue(85);

                worksheet.Cells["A3"].PutValue("Alice");
                worksheet.Cells["B3"].PutValue(30);
                worksheet.Cells["C3"].PutValue(85); // Same score as John

                worksheet.Cells["A4"].PutValue("Bob");
                worksheet.Cells["B4"].PutValue(22);
                worksheet.Cells["C4"].PutValue(78);

                worksheet.Cells["A5"].PutValue("Eve");
                worksheet.Cells["B5"].PutValue(28);
                worksheet.Cells["C5"].PutValue(85); // Same score as John & Alice

                // Configure the DataSorter
                DataSorter sorter = workbook.DataSorter;

                // Aspose.Cells performs stable sorting by default when multiple keys are not specified.
                // If a specific stable sorting flag is unavailable, we rely on the default behavior.

                // Sort by the "Score" column (index 2) in ascending order
                sorter.Key1 = 2;                     // Column index for Score
                sorter.Order1 = SortOrder.Ascending; // Ascending order

                // Define the range to be sorted (including header)
                CellArea sortArea = new CellArea
                {
                    StartRow = 0,    // Row 0 (A1) – header
                    EndRow = 4,      // Row 4 (A5) – last data row
                    StartColumn = 0, // Column A
                    EndColumn = 2    // Column C
                };

                // Perform the sort
                sorter.Sort(worksheet.Cells, sortArea);

                // Output the sorted data to the console
                Console.WriteLine("Sorted Data (stable sort by Score, ascending):");
                for (int row = 0; row <= sortArea.EndRow; row++)
                {
                    string name = worksheet.Cells[row, 0].StringValue;
                    int age = worksheet.Cells[row, 1].IntValue;
                    int score = worksheet.Cells[row, 2].IntValue;
                    Console.WriteLine($"{name}, Age: {age}, Score: {score}");
                }

                // Save the workbook to verify the result visually (optional)
                string outputPath = "StableSortedDemo.xlsx";

                // Ensure the output directory exists
                string directory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}