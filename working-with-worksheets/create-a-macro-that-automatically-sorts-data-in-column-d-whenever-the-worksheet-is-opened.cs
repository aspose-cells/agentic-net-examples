using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace SortOnOpenDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// This program demonstrates how to automatically sort the data in column D
        /// each time the workbook is opened (i.e., loaded).
        /// </summary>
        static void Main(string[] args)
        {
            const string inputPath = "DataToSort.xlsx";
            const string outputPath = "DataToSort_Sorted.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the file.
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Determine the used range.
                int maxRow = sheet.Cells.MaxDataRow;      // zero‑based
                int maxCol = sheet.Cells.MaxDataColumn;   // zero‑based

                if (maxRow < 0 || maxCol < 0)
                {
                    Console.WriteLine("The worksheet contains no data to sort.");
                }
                else
                {
                    // Extract rows into a list for sorting.
                    var rows = new List<object[]>();
                    for (int r = 0; r <= maxRow; r++)
                    {
                        var rowData = new object[maxCol + 1];
                        for (int c = 0; c <= maxCol; c++)
                        {
                            rowData[c] = sheet.Cells[r, c].Value;
                        }
                        rows.Add(rowData);
                    }

                    // Sort by column D (index 3). Handle nulls and mixed types.
                    rows.Sort((a, b) =>
                    {
                        object valA = a.Length > 3 ? a[3] : null;
                        object valB = b.Length > 3 ? b[3] : null;

                        // Treat null as less than any non‑null value.
                        if (valA == null && valB == null) return 0;
                        if (valA == null) return -1;
                        if (valB == null) return 1;

                        // Try numeric comparison first.
                        if (double.TryParse(valA.ToString(), out double numA) &&
                            double.TryParse(valB.ToString(), out double numB))
                        {
                            return numA.CompareTo(numB);
                        }

                        // Fallback to string comparison (case‑insensitive).
                        return string.Compare(valA.ToString(), valB.ToString(),
                                              StringComparison.OrdinalIgnoreCase);
                    });

                    // Write sorted data back to the worksheet.
                    for (int r = 0; r <= maxRow; r++)
                    {
                        var rowData = rows[r];
                        for (int c = 0; c <= maxCol; c++)
                        {
                            sheet.Cells[r, c].PutValue(rowData[c]);
                        }
                    }

                    Console.WriteLine($"Successfully sorted column D (index 3) in rows 0 to {maxRow}.");
                }

                // Save the sorted workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Sorted workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}