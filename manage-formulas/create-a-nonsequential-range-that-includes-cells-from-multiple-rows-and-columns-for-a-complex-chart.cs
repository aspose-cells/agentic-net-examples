using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace NonSequentialRangeChartDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Populate sample data in several separate blocks
                // Block 1: A1:B4
                for (int row = 0; row < 4; row++)
                {
                    cells[row, 0].PutValue($"Item {row + 1}");
                    cells[row, 1].PutValue(10 + row * 5);
                }

                // Block 2: D1:E3 (non‑contiguous with block 1)
                for (int row = 0; row < 3; row++)
                {
                    cells[row, 3].PutValue($"Alt {row + 1}");
                    cells[row, 4].PutValue(20 + row * 7);
                }

                // Block 3: G5:H7 (another separate area)
                for (int row = 4; row < 7; row++)
                {
                    cells[row, 6].PutValue($"Extra {row - 3}");
                    cells[row, 7].PutValue(30 + (row - 4) * 4);
                }

                // 3. Build a non‑sequential range string (used as chart source)
                string nonSequentialSource = $"{worksheet.Name}!A1:B4,{worksheet.Name}!D1:E3,{worksheet.Name}!G5:H7";

                // 4. Create a column chart positioned at rows 10‑25 and columns 0‑10
                int chartUpperLeftRow = 10;
                int chartUpperLeftColumn = 0;
                int chartLowerRightRow = 25;
                int chartLowerRightColumn = 10;

                // Add the chart (returns the chart index)
                int chartIndex = worksheet.Charts.Add(ChartType.Column, chartUpperLeftRow, chartUpperLeftColumn,
                                                      chartLowerRightRow, chartLowerRightColumn);
                Chart chart = worksheet.Charts[chartIndex];

                // 5. Add the non‑sequential range to the chart's series collection
                // The second parameter (true) indicates that the range contains category (X) data.
                chart.NSeries.Add(nonSequentialSource, true);

                // Optional: give the chart a title
                chart.Title.Text = "Complex Chart with Non‑Sequential Data";

                // 6. Save the workbook
                string outputPath = "NonSequentialRangeChart.xlsx";

                // Ensure the directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}