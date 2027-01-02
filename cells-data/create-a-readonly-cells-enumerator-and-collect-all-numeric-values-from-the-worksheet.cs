using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Path to the input workbook. Change as needed.
            string inputPath = "input.xlsx";

            Workbook workbook;
            if (File.Exists(inputPath))
            {
                // Load existing workbook
                workbook = new Workbook(inputPath);
            }
            else
            {
                // Create a new workbook with sample data if the file does not exist
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];

                // Populate some numeric and non‑numeric cells
                ws.Cells["A1"].PutValue(10);
                ws.Cells["B1"].PutValue("Text");
                ws.Cells["C1"].PutValue(25.5);
                ws.Cells["A2"].PutValue(7);
                ws.Cells["B2"].PutValue(DateTime.Now);
                ws.Cells["C2"].PutValue("123"); // string, not numeric
                ws.Cells["A3"].PutValue(-3);
                ws.Cells["B3"].PutValue(0);
                ws.Cells["C3"].PutValue(100);

                // Save the sample workbook for reference
                workbook.Save(inputPath);
                Console.WriteLine($"Sample workbook created at '{inputPath}'.");
            }

            // Work with the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Determine the used range (including all rows/columns that contain data)
            int maxRow = worksheet.Cells.MaxDataRow;      // zero‑based index
            int maxCol = worksheet.Cells.MaxDataColumn;   // zero‑based index

            // If the sheet is empty, there is nothing to enumerate
            if (maxRow < 0 || maxCol < 0)
            {
                Console.WriteLine("Worksheet contains no data.");
                return;
            }

            // Create a Range that covers the used area
            // Parameters: startRow, startColumn, totalRows, totalColumns
            Aspose.Cells.Range usedRange = worksheet.Cells.CreateRange(0, 0, maxRow + 1, maxCol + 1);

            // Obtain a read‑only enumerator for the cells in the range
            IEnumerator cellEnumerator = usedRange.GetEnumerator();

            // Collect numeric values
            List<double> numericValues = new List<double>();

            while (cellEnumerator.MoveNext())
            {
                Cell cell = cellEnumerator.Current as Cell;
                if (cell == null)
                    continue;

                // Check if the cell holds a numeric value
                if (cell.Type == CellValueType.IsNumeric)
                {
                    // The numeric value is stored as double internally
                    numericValues.Add(cell.DoubleValue);
                }
            }

            // Output the results
            Console.WriteLine($"Found {numericValues.Count} numeric value(s) in the worksheet:");
            foreach (double val in numericValues)
            {
                Console.WriteLine(val);
            }

            // Optionally, save the workbook (unchanged) to demonstrate that enumeration did not modify it
            string outputPath = "output.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved (unchanged) to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}