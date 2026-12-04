// Title: Identify non‑numeric X‑axis charts and convert them to Scatter charts with numeric X values using Aspose.Cells for .NET
// Common Searches: how to determine if an Excel chart uses a category X axis with Aspose.Cells C# | convert a column or bar chart to a scatter chart programmatically in Aspose.Cells | assign sequential numeric X values to a scatter series when category data is missing in Aspose.Cells | iterate through all worksheets and modify charts to have a numeric X axis using Aspose.Cells | save workbook after changing chart type to scatter in Aspose.Cells .NET
// Tags: detect chart X axis type Aspose.Cells | convert chart to scatter Aspose.Cells | assign numeric X values Aspose.Cells | generate index range for scatter series Aspose.Cells | update chart axis titles Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartAxisConversionDemo
{
    // The example loads an Excel workbook, scans every worksheet and chart, checks whether the chart's X‑axis is numeric by verifying if the chart type is Scatter, and converts non‑Scatter charts to Scatter while preserving Y‑values. It assigns X‑values from existing category data or generates a sequential index range, updates axis titles, and saves the modified workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths to the input and output workbooks.
                string inputPath = "input.xlsx";
                string outputPath = "output.xlsx";

                // Create a sample workbook if the input file does not exist.
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // Load the workbook safely.
                Workbook workbook;
                try
                {
                    workbook = new Workbook(inputPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook '{inputPath}': {ex.Message}");
                    return;
                }

                bool anyConversion = false;

                // Iterate through all worksheets and their charts.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    for (int i = 0; i < sheet.Charts.Count; i++)
                    {
                        Chart chart = sheet.Charts[i];

                        bool isXValueAxis = IsChartXValueAxis(chart);
                        Console.WriteLine($"Worksheet '{sheet.Name}', Chart #{i + 1} ({chart.Type}): X‑axis is {(isXValueAxis ? "Value" : "Category")} axis.");

                        if (!isXValueAxis)
                        {
                            Console.WriteLine("  -> Converting chart to Scatter (numeric X‑axis).");
                            ConvertChartToScatter(chart);
                            anyConversion = true;
                        }
                    }
                }

                // Save the workbook if any conversion occurred.
                if (anyConversion)
                {
                    try
                    {
                        // Ensure the output directory exists.
                        string outDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                        if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                        {
                            Directory.CreateDirectory(outDir);
                        }

                        workbook.Save(outputPath);
                        Console.WriteLine($"Converted workbook saved as '{outputPath}'.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to save workbook: {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine("No conversion was necessary; the workbook was not modified.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        // Determines whether the chart already uses a numeric X‑axis (Scatter types).
        private static bool IsChartXValueAxis(Chart chart)
        {
            // Only Scatter charts have a numeric X‑axis in Aspose.Cells.
            return chart.Type == ChartType.Scatter;
        }

        // Converts a non‑Scatter chart to a Scatter chart, preserving Y‑values and using category data (or generated indices) as X‑values.
        private static void ConvertChartToScatter(Chart chart)
        {
            try
            {
                SeriesCollection originalSeries = chart.NSeries;
                int seriesCount = originalSeries.Count;

                // Store Y‑value ranges for each series.
                string[] yRanges = new string[seriesCount];
                for (int s = 0; s < seriesCount; s++)
                {
                    yRanges[s] = originalSeries[s].Values;
                }

                // Category (X) data is common for non‑Scatter charts.
                string xRange = chart.NSeries.CategoryData;

                // Change chart type to Scatter.
                chart.Type = ChartType.Scatter;

                // Recreate series as Scatter series.
                chart.NSeries.Clear();
                for (int s = 0; s < seriesCount; s++)
                {
                    // Add Y‑values; false = vertical orientation.
                    chart.NSeries.Add(yRanges[s], false);

                    // Assign X‑values.
                    if (!string.IsNullOrEmpty(xRange))
                    {
                        chart.NSeries[s].XValues = xRange;
                    }
                    else
                    {
                        int pointCount = GetPointCountFromRange(yRanges[s], chart.Worksheet);
                        string generatedX = GenerateIndexRange(pointCount, chart.Worksheet);
                        chart.NSeries[s].XValues = generatedX;
                    }
                }

                // Update axis titles.
                chart.CategoryAxis.Title.Text = "X (Numeric)";
                chart.ValueAxis.Title.Text = "Y";
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to convert chart: {ex.Message}");
            }
        }

        // Returns the number of data points represented by a range string (e.g., "B2:B5").
        private static int GetPointCountFromRange(string range, Worksheet sheet)
        {
            try
            {
                if (string.IsNullOrEmpty(range))
                    return 0;

                string[] parts = range.Split(':');
                CellArea area;
                if (parts.Length == 2)
                    area = CellArea.CreateCellArea(parts[0], parts[1]);
                else
                    area = CellArea.CreateCellArea(range, range);

                return Math.Abs(area.EndRow - area.StartRow) + 1;
            }
            catch
            {
                // If parsing fails, assume a single point.
                return 1;
            }
        }

        // Generates a hidden column with sequential numbers and returns its address range.
        private static string GenerateIndexRange(int count, Worksheet sheet)
        {
            const int hiddenColumnIndex = 1000; // Column "ALL"
            int startRow = 0;
            int endRow = startRow + count - 1;

            for (int r = startRow; r <= endRow; r++)
            {
                sheet.Cells[r, hiddenColumnIndex].PutValue(r - startRow + 1);
            }

            string startCell = CellsHelper.CellIndexToName(startRow, hiddenColumnIndex);
            string endCell = CellsHelper.CellIndexToName(endRow, hiddenColumnIndex);
            return $"{startCell}:{endCell}";
        }

        // Creates a simple workbook with sample data and a column chart.
        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                ws.Cells["A1"].PutValue("Category");
                ws.Cells["A2"].PutValue("Jan");
                ws.Cells["A3"].PutValue("Feb");
                ws.Cells["A4"].PutValue("Mar");

                ws.Cells["B1"].PutValue("Sales");
                ws.Cells["B2"].PutValue(120);
                ws.Cells["B3"].PutValue(150);
                ws.Cells["B4"].PutValue(180);

                int chartIdx = ws.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = ws.Charts[chartIdx];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";
                chart.Title.Text = "Monthly Sales";

                wb.Save(path);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
            }
        }
    }
}
