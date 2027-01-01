// Title: Generate a histogram of numeric values from a chosen Excel column using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# read numeric values from a column and create histogram bins | How to group Excel column data into ranges with Aspose.Cells .NET | C# program to enumerate a worksheet column and count values per bin using Aspose.Cells | Set custom bin size when building histogram from Excel data with Aspose.Cells | Save histogram results to a new worksheet using Aspose.Cells in C#
// Tags: enumerate column values Aspose.Cells | group numeric cells into bins Aspose.Cells | write histogram worksheet Aspose.Cells | custom bin size parameter Aspose.Cells | sorted dictionary aggregation Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace HistogramGenerator
{
    // This C# utility loads an Excel workbook with Aspose.Cells, reads a user‑specified column, converts each cell to a numeric value, assigns it to a bin based on a configurable bin size (default 10), aggregates counts in a SortedDictionary, writes the bin start, bin end and count to a new "Histogram" worksheet, auto‑fits the columns, and saves the result to an output .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: HistogramGenerator <source.xlsx> <columnIndex> [binSize] [output.xlsx]");
                    return;
                }

                string sourcePath = args[0];
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                    return;
                }

                if (!int.TryParse(args[1], out int targetColumn))
                {
                    Console.WriteLine("Error: Column index must be an integer.");
                    return;
                }

                double binSize = 10.0; // default bin size
                if (args.Length >= 3 && !double.TryParse(args[2], out binSize))
                {
                    Console.WriteLine("Error: Bin size must be a numeric value.");
                    return;
                }
                if (binSize <= 0)
                {
                    Console.WriteLine("Error: Bin size must be greater than zero.");
                    return;
                }

                string outputPath = args.Length >= 4 ? args[3] : "HistogramResult.xlsx";

                // Load the workbook
                Workbook workbook = new Workbook(sourcePath);
                Worksheet sourceSheet = workbook.Worksheets[0]; // use the first worksheet
                Cells cells = sourceSheet.Cells;

                // Determine the used range
                int maxRow = cells.MaxDataRow; // zero‑based index of the last row containing data
                if (maxRow < 0)
                {
                    Console.WriteLine("Error: The source worksheet does not contain any data.");
                    return;
                }

                // Dictionary to hold bin start value -> count
                SortedDictionary<double, int> histogram = new SortedDictionary<double, int>();

                // Enumerate the target column and populate histogram
                Console.WriteLine($"Enumerating column {targetColumn} and grouping values into bins of size {binSize}...");
                for (int row = 0; row <= maxRow; row++)
                {
                    Cell cell = cells[row, targetColumn];
                    if (cell == null || cell.Type == CellValueType.IsNull)
                    {
                        // Skip empty cells
                        continue;
                    }

                    // Attempt to read numeric value
                    double numericValue;
                    if (cell.Type == CellValueType.IsNumeric)
                    {
                        numericValue = cell.DoubleValue;
                    }
                    else if (double.TryParse(cell.StringValue, out numericValue))
                    {
                        // Parsed from string representation
                    }
                    else
                    {
                        Console.WriteLine($"Warning: Non‑numeric value at row {row + 1}, column {targetColumn + 1} ignored.");
                        continue;
                    }

                    // Determine bin start (floor to nearest multiple of binSize)
                    double binStart = Math.Floor(numericValue / binSize) * binSize;
                    if (!histogram.ContainsKey(binStart))
                    {
                        histogram[binStart] = 0;
                    }
                    histogram[binStart]++;

                    // Optional: output each enumerated value
                    Console.WriteLine($"Row {row + 1}: Value = {numericValue}, BinStart = {binStart}");
                }

                // Create a new worksheet for the histogram result
                Worksheet resultSheet = workbook.Worksheets[workbook.Worksheets.Add()];
                resultSheet.Name = "Histogram";
                Cells resultCells = resultSheet.Cells;

                // Write header
                resultCells[0, 0].PutValue("Bin Start");
                resultCells[0, 1].PutValue("Bin End");
                resultCells[0, 2].PutValue("Count");

                // Write histogram data
                int outputRow = 1;
                foreach (KeyValuePair<double, int> kvp in histogram)
                {
                    double start = kvp.Key;
                    double end = start + binSize - double.Epsilon; // inclusive upper bound approximation
                    resultCells[outputRow, 0].PutValue(start);
                    resultCells[outputRow, 1].PutValue(end);
                    resultCells[outputRow, 2].PutValue(kvp.Value);
                    outputRow++;
                }

                // Auto‑fit columns for better readability
                resultSheet.AutoFitColumn(0);
                resultSheet.AutoFitColumn(1);
                resultSheet.AutoFitColumn(2);

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Histogram successfully written to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output full exception details
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
