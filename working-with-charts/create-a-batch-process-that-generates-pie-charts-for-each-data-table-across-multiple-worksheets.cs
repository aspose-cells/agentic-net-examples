using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace BatchPieChartGenerator
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            const string inputPath = "input.xlsx";
            const string outputPath = "output_with_pie_charts.xlsx";

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                var workbook = new Workbook(inputPath);

                // Iterate over each worksheet in the workbook
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    try
                    {
                        Cells cells = sheet.Cells;
                        int maxRow = cells.MaxDataRow;      // zero‑based index of last row with data
                        int maxCol = cells.MaxDataColumn;   // zero‑based index of last column with data

                        // Skip empty sheets
                        if (maxRow < 0 || maxCol < 0)
                        {
                            Console.WriteLine($"Worksheet \"{sheet.Name}\" is empty. Skipping.");
                            continue;
                        }

                        // Ensure at least two columns (A for categories, B for values)
                        if (maxCol < 1)
                        {
                            Console.WriteLine($"Worksheet \"{sheet.Name}\" does not contain enough columns for a pie chart. Skipping.");
                            continue;
                        }

                        // Build address strings for data and category ranges (starting at row 2)
                        string dataRange = $"B2:B{maxRow + 1}";
                        string categoryRange = $"A2:A{maxRow + 1}";

                        // Verify that column B contains at least one numeric value
                        bool hasNumeric = false;
                        for (int r = 1; r <= maxRow; r++) // row index 1 == Excel row 2
                        {
                            if (cells[r, 1].Type == CellValueType.IsNumeric)
                            {
                                hasNumeric = true;
                                break;
                            }
                        }

                        if (!hasNumeric)
                        {
                            Console.WriteLine($"Worksheet \"{sheet.Name}\" does not contain numeric values in column B. Skipping.");
                            continue;
                        }

                        // Position the chart below the data table
                        int chartStartRow = maxRow + 3;
                        int chartStartColumn = 0;
                        int chartEndRow = chartStartRow + 15;
                        int chartEndColumn = chartStartColumn + 7;

                        int chartIndex = sheet.Charts.Add(ChartType.Pie, chartStartRow, chartStartColumn, chartEndRow, chartEndColumn);
                        Chart pieChart = sheet.Charts[chartIndex];

                        // Set data source
                        pieChart.NSeries.Add(dataRange, true);
                        pieChart.NSeries.CategoryData = categoryRange;

                        // Chart title
                        pieChart.Title.Text = $"Pie Chart – {sheet.Name}";
                        pieChart.Title.IsVisible = true;

                        // Show data labels with percentages
                        pieChart.NSeries[0].DataLabels.ShowValue = true;
                        pieChart.NSeries[0].DataLabels.ShowPercentage = true;

                        Console.WriteLine($"Added pie chart to worksheet \"{sheet.Name}\" using range {dataRange}.");
                    }
                    catch (Exception exSheet)
                    {
                        Console.WriteLine($"Error processing worksheet \"{sheet.Name}\": {exSheet.Message}");
                    }
                }

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with pie charts to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}