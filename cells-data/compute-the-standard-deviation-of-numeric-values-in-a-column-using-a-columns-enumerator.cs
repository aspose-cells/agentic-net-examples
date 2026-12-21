// Title: Compute sample standard deviation of numeric values in an Excel column using Aspose.Cells Columns enumerator (C#)
// Common Searches: how to calculate standard deviation for a column with Aspose.Cells in C# | using Aspose.Cells Columns enumerator to read numeric cells from Excel | sample standard deviation formula implementation with Aspose.Cells C# | iterate over worksheet columns to find data in Aspose.Cells | C# code to compute column statistics using Aspose.Cells Columns collection
// Tags: Aspose.Cells column standard deviation calculation | Columns enumerator usage Aspose.Cells C# | extract numeric values from Excel column Aspose.Cells | sample standard deviation implementation C# Aspose.Cells | iterate worksheet columns Aspose.Cells API

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace StdDevByColumnsEnumerator
{
    // The example creates a workbook, fills column A with numeric data, locates the column via the Columns enumerator, collects numeric cells, manually computes the sample standard deviation, outputs the result, and saves the file as StdDevResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and fill sample numeric data in column A
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data (you can replace this with loading an existing file)
                double[] sampleValues = { 12.5, 15.0, 9.8, 20.3, 14.1, 11.0, 18.6 };
                for (int i = 0; i < sampleValues.Length; i++)
                {
                    sheet.Cells[i, 0].PutValue(sampleValues[i]); // Column 0 = "A"
                }

                // ------------------------------------------------------------
                // 2. Use the Columns enumerator to locate the target column
                // ------------------------------------------------------------
                // In this example we compute the standard deviation for the first column (index 0)
                Column targetColumn = null;
                foreach (Column col in sheet.Cells.Columns)
                {
                    if (col.Index == 0) // looking for column A
                    {
                        targetColumn = col;
                        break;
                    }
                }

                if (targetColumn == null)
                {
                    Console.WriteLine("Target column not found.");
                    return;
                }

                // ------------------------------------------------------------
                // 3. Gather numeric values from the identified column
                // ------------------------------------------------------------
                List<double> numericValues = new List<double>();
                int maxRow = sheet.Cells.MaxDataRow; // last row that contains data

                for (int row = 0; row <= maxRow; row++)
                {
                    Cell cell = sheet.Cells[row, targetColumn.Index];
                    if (cell.Type == CellValueType.IsNumeric)
                    {
                        numericValues.Add(cell.DoubleValue);
                    }
                }

                if (numericValues.Count == 0)
                {
                    Console.WriteLine("No numeric data found in the column.");
                    return;
                }

                // ------------------------------------------------------------
                // 4. Compute standard deviation (sample standard deviation)
                // ------------------------------------------------------------
                double mean = 0.0;
                foreach (double v in numericValues)
                    mean += v;
                mean /= numericValues.Count;

                double sumSqDiff = 0.0;
                foreach (double v in numericValues)
                    sumSqDiff += Math.Pow(v - mean, 2);

                // Guard against division by zero when only one value is present
                double stdDev = numericValues.Count > 1
                    ? Math.Sqrt(sumSqDiff / (numericValues.Count - 1))
                    : 0.0;

                // ------------------------------------------------------------
                // 5. Output the result
                // ------------------------------------------------------------
                Console.WriteLine($"Standard Deviation of column {targetColumn.Index + 1} (A): {stdDev:F4}");

                // Optional: Save the workbook to verify the data (not required for the calculation)
                workbook.Save("StdDevResult.xlsx");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
