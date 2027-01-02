using System;
using System.Collections;
using Aspose.Cells;

namespace AsposeCellsRowSumExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Change as needed.
            string inputPath = "input.xlsx";

            Workbook workbook = null;

            // Try to load an existing workbook; if it fails, create a new one with sample data.
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            catch (Exception loadEx)
            {
                Console.WriteLine($"Failed to load workbook: {loadEx.Message}");
                Console.WriteLine("Creating a new workbook with sample numeric data in column A.");

                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate first column (A) with some numbers for demonstration.
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(20);
                sheet.Cells["A3"].PutValue(30);
                sheet.Cells["A4"].PutValue(40);
                sheet.Cells["A5"].PutValue(50);

                // Save the newly created workbook so that subsequent runs can load it.
                try
                {
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Error saving sample workbook: {saveEx.Message}");
                }
            }

            // Ensure we have a valid workbook reference.
            if (workbook == null)
            {
                Console.WriteLine("Unable to obtain a workbook instance. Exiting.");
                return;
            }

            // Get the first worksheet (index 0). Adjust if you need a different sheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Get the collection of rows that actually contain data.
            RowCollection rows = worksheet.Cells.Rows;

            double sum = 0.0;
            int processedRowCount = 0;

            // Obtain an enumerator for the rows collection.
            IEnumerator rowEnumerator = rows.GetEnumerator();

            while (rowEnumerator.MoveNext())
            {
                // Each element is a Row object.
                Row row = rowEnumerator.Current as Row;
                if (row == null)
                {
                    // Defensive check – should never happen.
                    continue;
                }

                // Access the first cell in the row (column index 0, i.e., column A).
                // The Row indexer returns a Cell; if the cell does not exist it will be instantiated.
                Cell firstCell = row[0];

                // Only consider numeric values; ignore nulls, strings, or errors.
                if (firstCell != null && firstCell.Type == CellValueType.IsNumeric)
                {
                    double cellValue = firstCell.DoubleValue;
                    sum += cellValue;
                    processedRowCount++;
                }
            }

            Console.WriteLine($"Processed {processedRowCount} rows containing numeric values in column A.");
            Console.WriteLine($"Sum of values in the first column: {sum}");

            // Optionally, write the sum back to the worksheet (e.g., cell B1) and save.
            try
            {
                worksheet.Cells["B1"].PutValue("Sum of A column:");
                worksheet.Cells["B2"].PutValue(sum);
                string outputPath = "output_with_sum.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook with sum saved to \"{outputPath}\".");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine($"Error saving workbook with sum: {saveEx.Message}");
            }
        }
    }
}