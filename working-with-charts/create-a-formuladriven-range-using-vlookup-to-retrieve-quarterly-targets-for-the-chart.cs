using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Tables;

namespace VLookupChartExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook.
                Workbook workbook = new Workbook();

                // 2. Get the default worksheet and name it "Data".
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // 3. Populate the source data table (Quarterly Targets).
                //    Columns: A - Quarter, B - Target
                Cells dataCells = dataSheet.Cells;
                dataCells["A1"].PutValue("Quarter");
                dataCells["B1"].PutValue("Target");

                string[] quarters = { "Q1", "Q2", "Q3", "Q4" };
                double[] targets = { 120000, 150000, 130000, 160000 };

                for (int i = 0; i < quarters.Length; i++)
                {
                    dataCells[i + 1, 0].PutValue(quarters[i]);   // Column A
                    dataCells[i + 1, 1].PutValue(targets[i]);   // Column B
                }

                // 4. Convert the source range into a ListObject (table) for better readability.
                //    Table range: A1:B5
                ListObjectCollection tables = dataSheet.ListObjects;
                int tableIndex = tables.Add(0, 0, quarters.Length, 1, true);
                ListObject targetTable = tables[tableIndex];
                targetTable.DisplayName = "QuarterlyTargets";
                targetTable.ShowHeaderRow = true;
                targetTable.ShowTotals = false;

                // 5. Add a second worksheet for chart data and name it "ChartData".
                int chartSheetIndex = workbook.Worksheets.Add();
                Worksheet chartSheet = workbook.Worksheets[chartSheetIndex];
                chartSheet.Name = "ChartData";

                // 6. Populate the lookup keys (quarters) in ChartData sheet.
                Cells chartCells = chartSheet.Cells;
                chartCells["A1"].PutValue("Quarter");
                chartCells["B1"].PutValue("Target (Lookup)");

                for (int i = 0; i < quarters.Length; i++)
                {
                    // Column A: Quarter names (same as source)
                    chartCells[i + 1, 0].PutValue(quarters[i]);

                    // Column B: VLOOKUP formula to retrieve the target from the source table.
                    // Formula syntax: =VLOOKUP(A2,Data!$A$2:$B$5,2,FALSE)
                    string formula = string.Format(
                        "=VLOOKUP(A{0},Data!$A$2:$B$5,2,FALSE)",
                        i + 2);
                    chartCells[i + 1, 1].Formula = formula;
                }

                // 7. Calculate all formulas so that the lookup results are materialized.
                workbook.CalculateFormula();

                // 8. Create a column chart based on the lookup results.
                //    The chart will use the range A1:B5 on the ChartData sheet.
                int chartIndex = chartSheet.Charts.Add(ChartType.Column, 7, 0, 25, 8);
                Chart chart = chartSheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Optional: Set chart title and axis titles.
                chart.Title.Text = "Quarterly Targets (VLOOKUP)";
                chart.CategoryAxis.Title.Text = "Quarter";
                chart.ValueAxis.Title.Text = "Target";

                // 9. Save the workbook to a file.
                string outputPath = "QuarterlyTargetsVLookupChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine("Workbook created successfully: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}