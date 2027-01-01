using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartAxisAndFreeze
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be used for the chart
                // -----------------------------------------------------------------
                // Header row (will be frozen)
                worksheet.Cells["A1"].PutValue("Month");
                worksheet.Cells["B1"].PutValue("Sales");

                // Data rows
                string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
                double[] sales = { 1200, 1500, 1800, 1300, 1700, 2000 };

                for (int i = 0; i < months.Length; i++)
                {
                    worksheet.Cells[i + 2, 0].PutValue(months[i]);   // Column A (0‑based)
                    worksheet.Cells[i + 2, 1].PutValue(sales[i]);   // Column B (1‑based)
                }

                // -----------------------------------------------------------------
                // 3. Add a chart to the worksheet
                // -----------------------------------------------------------------
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 9, 0, 25, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                // Category (X) data – months (A3:A8)
                // Values (Y) data – sales (B3:B8)
                chart.NSeries.Add("B3:B8", true);
                chart.NSeries.CategoryData = "A3:A8";

                // -----------------------------------------------------------------
                // 4. Configure chart axes
                // -----------------------------------------------------------------
                // ---- Value (Y) Axis ----
                Axis valueAxis = chart.ValueAxis;
                valueAxis.IsAutomaticMinValue = false;
                valueAxis.MinValue = 0;
                valueAxis.IsAutomaticMaxValue = false;
                valueAxis.MaxValue = 2500;
                valueAxis.IsAutomaticMajorUnit = false;
                valueAxis.MajorUnit = 500;
                valueAxis.IsAutomaticMinorUnit = false;
                valueAxis.MinorUnit = 100;
                valueAxis.Title.Text = "Sales (USD)";
                valueAxis.Title.IsVisible = true;
                valueAxis.Title.Font.Name = "Calibri";
                valueAxis.Title.Font.Size = 12;
                valueAxis.Title.Font.Color = Color.DarkBlue;
                valueAxis.TickLabelPosition = TickLabelPositionType.NextToAxis;
                valueAxis.CrossAt = 0;
                valueAxis.CrossType = CrossType.Minimum;

                // ---- Category (X) Axis ----
                Axis categoryAxis = chart.CategoryAxis;
                categoryAxis.Title.Text = "Month";
                categoryAxis.Title.IsVisible = true;
                categoryAxis.Title.Font.Name = "Calibri";
                categoryAxis.Title.Font.Size = 12;
                categoryAxis.Title.Font.Color = Color.DarkGreen;
                categoryAxis.IsAutomaticMajorUnit = true; // let Excel decide spacing for categories
                categoryAxis.TickLabelPosition = TickLabelPositionType.NextToAxis;
                categoryAxis.HasMultiLevelLabels = false;

                // ---- Chart Title ----
                chart.Title.Text = "Monthly Sales Overview";
                chart.Title.IsVisible = true;
                chart.Title.Font.Name = "Calibri";
                chart.Title.Font.Size = 14;
                chart.Title.Font.Color = Color.Maroon;

                // -----------------------------------------------------------------
                // 5. Freeze the rows that contain axis labels (header row)
                // -----------------------------------------------------------------
                // Freeze the first two rows (rows 0 and 1). The split occurs at row index 2.
                // Parameters: row, column, freezedRows, freezedColumns
                worksheet.FreezePanes(2, 0, 2, 0);

                // -----------------------------------------------------------------
                // 6. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "ChartWithConfiguredAxesAndFrozenRows.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}