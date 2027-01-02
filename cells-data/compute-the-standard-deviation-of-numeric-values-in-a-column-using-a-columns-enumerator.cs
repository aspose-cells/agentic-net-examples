using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace StdDevColumnExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the workbook that will be created (or loaded if it already exists)
                string workbookPath = "output.xlsx";

                Workbook workbook;
                // Load an existing workbook if it exists; otherwise create a new one
                if (File.Exists(workbookPath))
                {
                    workbook = new Workbook(workbookPath);
                }
                else
                {
                    workbook = new Workbook();
                }

                Worksheet sheet = workbook.Worksheets[0];

                // Populate column A (index 0) with sample numeric data
                double[] sampleData = { 12.5, 15.0, 13.2, 14.8, 16.1, 11.9, 13.7, 14.3, 15.6, 12.0 };
                for (int i = 0; i < sampleData.Length; i++)
                {
                    sheet.Cells[i, 0].PutValue(sampleData[i]); // Column A
                }

                // Locate the desired column (A) using the Columns enumerator
                int targetColumnIndex = -1;
                foreach (Column col in sheet.Cells.Columns)
                {
                    if (col.Index == 0) // column A
                    {
                        targetColumnIndex = col.Index;
                        break;
                    }
                }

                if (targetColumnIndex == -1)
                {
                    Console.WriteLine("Target column not found.");
                    return;
                }

                // Collect numeric values from the target column
                List<double> values = new List<double>();
                int maxRow = sheet.Cells.MaxDataRow;
                for (int row = 0; row <= maxRow; row++)
                {
                    Cell cell = sheet.Cells[row, targetColumnIndex];
                    if (cell.Type == CellValueType.IsNumeric)
                    {
                        values.Add(cell.DoubleValue);
                    }
                }

                if (values.Count < 2)
                {
                    Console.WriteLine("Not enough numeric data to compute standard deviation.");
                    return;
                }

                // Compute mean
                double sum = 0;
                foreach (double v in values) sum += v;
                double mean = sum / values.Count;

                // Compute sample variance (denominator n‑1)
                double sumSqDiff = 0;
                foreach (double v in values)
                {
                    double diff = v - mean;
                    sumSqDiff += diff * diff;
                }
                double variance = sumSqDiff / (values.Count - 1);

                // Standard deviation
                double stdDev = Math.Sqrt(variance);

                // Output the result
                Console.WriteLine($"Standard deviation of column A: {stdDev}");

                // Write label and result back to the worksheet
                // B1 – label
                sheet.Cells[0, 1].PutValue("StdDev");
                // C1 – numeric result with style
                Cell resultCell = sheet.Cells[0, 2];
                resultCell.PutValue(stdDev);

                // Create a style using the recommended API
                Style style = workbook.CreateStyle();
                style.Font.Color = System.Drawing.Color.Blue;
                style.Font.Size = 12;
                resultCell.SetStyle(style);

                // Save the workbook
                workbook.Save(workbookPath);
                Console.WriteLine($"Workbook saved to {workbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}