using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace HistogramGenerator
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Expected arguments:
        ///   0 - Path to the source Excel file (must exist).
        ///   1 - Path where the result Excel file will be saved (will be overwritten if exists).
        ///   2 - Zero‑based column index to enumerate (e.g., 0 for column A).
        ///   3 - Number of bins to create for the histogram (positive integer).
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // ---------- Validate arguments ----------
                if (args.Length != 4)
                {
                    Console.WriteLine("Usage: HistogramGenerator <source.xlsx> <result.xlsx> <columnIndex> <binCount>");
                    return;
                }

                string sourcePath = args[0];
                string resultPath = args[1];
                if (!int.TryParse(args[2], out int columnIndex) || columnIndex < 0)
                {
                    Console.WriteLine("Error: columnIndex must be a non‑negative integer.");
                    return;
                }
                if (!int.TryParse(args[3], out int binCount) || binCount <= 0)
                {
                    Console.WriteLine("Error: binCount must be a positive integer.");
                    return;
                }

                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                    return;
                }

                // ---------- Load workbook ----------
                // Exact signature: new Workbook(string fileName)
                Workbook workbook = new Workbook(sourcePath);
                Worksheet sourceSheet = workbook.Worksheets[0]; // use the first worksheet
                Cells sourceCells = sourceSheet.Cells;

                // ---------- Determine data range ----------
                // Find the last row that contains data in the specified column.
                int maxRow = sourceCells.MaxDataRow; // zero‑based index of the last row with data in any column
                // Ensure we only consider rows where the target column has a numeric value.
                List<double> values = new List<double>();
                for (int row = 0; row <= maxRow; row++)
                {
                    Cell cell = sourceCells[row, columnIndex];
                    if (cell != null && cell.Type == CellValueType.IsNumeric)
                    {
                        double val = cell.DoubleValue;
                        values.Add(val);
                    }
                }

                if (values.Count == 0)
                {
                    Console.WriteLine($"No numeric data found in column index {columnIndex}.");
                    return;
                }

                // ---------- Compute bin boundaries ----------
                double minValue = double.MaxValue;
                double maxValue = double.MinValue;
                foreach (double v in values)
                {
                    if (v < minValue) minValue = v;
                    if (v > maxValue) maxValue = v;
                }

                // If all values are identical, create a single bin.
                if (Math.Abs(maxValue - minValue) < double.Epsilon)
                {
                    binCount = 1;
                }

                double binSize = (maxValue - minValue) / binCount;
                // Guard against zero bin size due to rounding.
                if (binSize == 0) binSize = 1;

                // Prepare bins: each bin is represented by its lower inclusive bound.
                double[] binLowerBounds = new double[binCount];
                for (int i = 0; i < binCount; i++)
                {
                    binLowerBounds[i] = minValue + i * binSize;
                }

                // ---------- Count values per bin ----------
                int[] binCounts = new int[binCount];
                foreach (double v in values)
                {
                    int binIndex;
                    if (v == maxValue)
                    {
                        // Ensure the maximum value falls into the last bin.
                        binIndex = binCount - 1;
                    }
                    else
                    {
                        binIndex = (int)((v - minValue) / binSize);
                        // Safety check for rounding errors.
                        if (binIndex < 0) binIndex = 0;
                        if (binIndex >= binCount) binIndex = binCount - 1;
                    }
                    binCounts[binIndex]++;
                }

                // ---------- Write histogram to a new worksheet ----------
                // Exact signature: Worksheets.Add(string sheetName)
                Worksheet histSheet = workbook.Worksheets.Add("Histogram");
                Cells histCells = histSheet.Cells;

                // Header row
                histCells[0, 0].PutValue("Bin Start");
                histCells[0, 1].PutValue("Bin End");
                histCells[0, 2].PutValue("Count");

                // Populate rows
                for (int i = 0; i < binCount; i++)
                {
                    double start = binLowerBounds[i];
                    double end = (i == binCount - 1) ? maxValue : binLowerBounds[i] + binSize;
                    histCells[i + 1, 0].PutValue(start);
                    histCells[i + 1, 1].PutValue(end);
                    histCells[i + 1, 2].PutValue(binCounts[i]);
                }

                // Auto‑fit columns for better readability.
                // Exact signature: AutoFitColumn(int columnIndex)
                histSheet.AutoFitColumn(0);
                histSheet.AutoFitColumn(1);
                histSheet.AutoFitColumn(2);

                // ---------- Save result ----------
                // Exact signature: workbook.Save(string fileName)
                workbook.Save(resultPath);
                Console.WriteLine($"Histogram successfully generated and saved to \"{resultPath}\".");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output full exception details.
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}