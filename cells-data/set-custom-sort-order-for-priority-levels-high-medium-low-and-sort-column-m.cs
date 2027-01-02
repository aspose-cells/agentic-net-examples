using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace CustomSortExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            string inputPath = "input.xlsx";
            string outputPath = "sorted.xlsx";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: '{inputPath}'.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Determine the last row that contains data.
                int lastRow = worksheet.Cells.MaxDataRow;

                // Column M (zero‑based index 12) values.
                const int columnIndex = 12;

                // Extract values from column M.
                List<string> values = new List<string>();
                for (int row = 0; row <= lastRow; row++)
                {
                    values.Add(worksheet.Cells[row, columnIndex].StringValue);
                }

                // Define custom priority order.
                var priority = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
                {
                    { "High",   0 },
                    { "Medium", 1 },
                    { "Low",    2 }
                };

                // Sort values according to the custom list.
                values.Sort((a, b) =>
                {
                    int aRank = priority.ContainsKey(a) ? priority[a] : int.MaxValue;
                    int bRank = priority.ContainsKey(b) ? priority[b] : int.MaxValue;
                    return aRank.CompareTo(bRank);
                });

                // Write the sorted values back to column M.
                for (int row = 0; row <= lastRow; row++)
                {
                    worksheet.Cells[row, columnIndex].PutValue(values[row]);
                }

                // Save the sorted workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sorting completed successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the sorting process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}