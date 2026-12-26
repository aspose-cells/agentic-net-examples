using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Charts;

namespace AsposeCellsListObjectDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "InputData.xlsx";
            string outputPath = "OutputWithTableAndChart.xlsx";

            try
            {
                // -----------------------------------------------------------------
                // 1. Load workbook (or create a new one with sample data if missing)
                // -----------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    Cells cells = ws.Cells;

                    // Populate sample data (A1:D10)
                    cells[0, 0].PutValue("Category");
                    cells[0, 1].PutValue("Q1");
                    cells[0, 2].PutValue("Q2");
                    cells[0, 3].PutValue("Q3");

                    Random rnd = new Random();
                    string[] categories = { "Product A", "Product B", "Product C", "Product D", "Product E" };
                    for (int row = 1; row <= categories.Length; row++)
                    {
                        cells[row, 0].PutValue(categories[row - 1]);
                        for (int col = 1; col <= 3; col++)
                        {
                            cells[row, col].PutValue(rnd.Next(50, 200));
                        }
                    }

                    // Save the generated sample so the user can see it
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook created at \"{inputPath}\".");
                }

                // -----------------------------------------------------------------
                // 2. Get the first worksheet and define the data range to convert
                // -----------------------------------------------------------------
                Worksheet worksheet = workbook.Worksheets[0];
                // Assuming data occupies A1:D6 (adjust if your data differs)
                int startRow = 0;      // zero‑based index (A1)
                int startColumn = 0;   // column A
                int endRow = 5;        // row 6 (index 5)
                int endColumn = 3;     // column D (index 3)

                // -----------------------------------------------------------------
                // 3. Convert the range into a ListObject (Excel Table)
                // -----------------------------------------------------------------
                ListObjectCollection tables = worksheet.ListObjects;
                int tableIndex = tables.Add(startRow, startColumn, endRow, endColumn, true);
                ListObject table = tables[tableIndex];

                // Optional: give the table a friendly name and enable totals row
                table.DisplayName = "SalesData";
                table.ShowTotals = true;
                // Example: set totals calculation for numeric columns
                for (int i = 1; i <= 3; i++) // columns B, C, D
                {
                    table.ListColumns[i].TotalsCalculation = TotalsCalculation.Sum;
                }

                // Apply a built‑in style (optional)
                table.TableStyleType = TableStyleType.TableStyleMedium9;

                Console.WriteLine($"Range converted to ListObject \"{table.DisplayName}\".");

                // -----------------------------------------------------------------
                // 4. Create a chart that references the table – it will update automatically
                // -----------------------------------------------------------------
                // Add a chart (e.g., clustered column) below the table
                int chartTopRow = endRow + 2;   // leave one empty row
                int chartLeftColumn = startColumn;
                int chartBottomRow = chartTopRow + 15;
                int chartRightColumn = startColumn + 7;

                int chartIdx = worksheet.Charts.Add(ChartType.Column, chartTopRow, chartLeftColumn, chartBottomRow, chartRightColumn);
                Chart chart = worksheet.Charts[chartIdx];

                // Use the table name as the data source for the series
                // The NSeries.Add method can accept a range string; using the table name ensures dynamic updates
                // Example: "SalesData[Q1]" etc. We'll add three series for Q1‑Q3
                chart.NSeries.Add($"=SalesData[Q1]", true);
                chart.NSeries[0].Name = "Q1";

                chart.NSeries.Add($"=SalesData[Q2]", true);
                chart.NSeries[1].Name = "Q2";

                chart.NSeries.Add($"=SalesData[Q3]", true);
                chart.NSeries[2].Name = "Q3";

                // Set the category (X‑axis) data to the first column of the table
                chart.NSeries.CategoryData = $"=SalesData[Category]";

                // Chart title and legend
                chart.Title.Text = "Quarterly Sales by Product";
                chart.ShowLegend = true;
                chart.Legend.Position = LegendPositionType.Bottom;

                Console.WriteLine("Chart created and linked to the ListObject.");

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}