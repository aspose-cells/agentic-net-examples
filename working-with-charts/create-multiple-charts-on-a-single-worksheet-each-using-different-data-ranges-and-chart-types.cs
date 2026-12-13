// Title: Create a column chart, a pie chart, and a line chart with separate data ranges on the same worksheet using Aspose.Cells for .NET (C#)
// Common Searches: how to place a column, pie, and line chart on one worksheet with Aspose.Cells C# | Aspose.Cells C# example for adding multiple charts with different data ranges | set legend position and data labels for each chart in an Aspose.Cells workbook | apply a built‑in chart style to all charts in an Aspose.Cells worksheet | populate separate data tables and bind them to individual charts using Aspose.Cells .NET
// Tags: Aspose.Cells add column chart C# | Aspose.Cells add pie chart C# | Aspose.Cells add line chart C# | Aspose.Cells bind chart to specific cell range | Aspose.Cells set chart legend position | Aspose.Cells configure data labels for pie chart | Aspose.Cells apply built‑in chart style | Aspose.Cells save workbook as XLSX

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace MultipleChartsDemo
{
    // The example creates a new workbook, fills three distinct data tables (quarterly sales, product units, monthly temperature), and adds a column chart, a pie chart, and a line chart to the same worksheet. Each chart uses its own cell range for values and categories, has a custom title, legend placement, and data‑label settings, applies a built‑in style and a light background, and the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Populate sample data for three different chart data sets
                // ------------------------------------------------------------

                // Data set 1 – Sales by Quarter (used for Column chart)
                sheet.Cells["A1"].PutValue("Quarter");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");
                sheet.Cells["B2"].PutValue(15000);
                sheet.Cells["B3"].PutValue(20000);
                sheet.Cells["B4"].PutValue(18000);
                sheet.Cells["B5"].PutValue(22000);

                // Data set 2 – Product distribution (used for Pie chart)
                sheet.Cells["D1"].PutValue("Product");
                sheet.Cells["E1"].PutValue("Units");
                sheet.Cells["D2"].PutValue("Widgets");
                sheet.Cells["D3"].PutValue("Gadgets");
                sheet.Cells["D4"].PutValue("Doohickeys");
                sheet.Cells["E2"].PutValue(120);
                sheet.Cells["E3"].PutValue(80);
                sheet.Cells["E4"].PutValue(100);

                // Data set 3 – Monthly temperature (used for Line chart)
                sheet.Cells["G1"].PutValue("Month");
                sheet.Cells["H1"].PutValue("Temp");
                string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec" };
                double[] temps = { 30, 32, 45, 55, 65, 75, 80, 78, 70, 58, 45, 35 };
                for (int i = 0; i < months.Length; i++)
                {
                    sheet.Cells[i + 1, 6].PutValue(months[i]); // Column G (index 6)
                    sheet.Cells[i + 1, 7].PutValue(temps[i]); // Column H (index 7)
                }

                // ------------------------------------------------------------
                // Add a Column chart for Sales by Quarter
                // ------------------------------------------------------------
                int columnChartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 22, 9);
                Chart columnChart = sheet.Charts[columnChartIndex];
                columnChart.Title.Text = "Quarterly Sales";
                columnChart.NSeries.Add("B2:B5", true);               // Values
                columnChart.NSeries.CategoryData = "A2:A5";          // Categories
                columnChart.Legend.Position = LegendPositionType.Bottom;

                // ------------------------------------------------------------
                // Add a Pie chart for Product distribution
                // ------------------------------------------------------------
                int pieChartIndex = sheet.Charts.Add(ChartType.Pie, 7, 10, 22, 19);
                Chart pieChart = sheet.Charts[pieChartIndex];
                pieChart.Title.Text = "Product Units Distribution";
                pieChart.NSeries.Add("E2:E4", true);                 // Values
                pieChart.NSeries.CategoryData = "D2:D4";            // Categories
                // Configure data labels on the first series
                Series pieSeries = pieChart.NSeries[0];
                pieSeries.DataLabels.ShowCategoryName = true;
                pieSeries.DataLabels.ShowPercentage = true;
                pieChart.Legend.Position = LegendPositionType.Right;

                // ------------------------------------------------------------
                // Add a Line chart for Monthly Temperature
                // ------------------------------------------------------------
                int lineChartIndex = sheet.Charts.Add(ChartType.Line, 23, 0, 38, 9);
                Chart lineChart = sheet.Charts[lineChartIndex];
                lineChart.Title.Text = "Average Monthly Temperature";
                lineChart.NSeries.Add("H2:H13", true);               // Values
                lineChart.NSeries.CategoryData = "G2:G13";          // Categories
                // Configure data labels on the first series
                Series lineSeries = lineChart.NSeries[0];
                lineSeries.DataLabels.ShowValue = true;
                lineChart.Legend.Position = LegendPositionType.Bottom;

                // ------------------------------------------------------------
                // Optional: Fine‑tune chart appearance (same for all charts)
                // ------------------------------------------------------------
                foreach (Chart ch in sheet.Charts)
                {
                    // Apply a built‑in style (index 2)
                    ch.Style = 2;

                    // Light background for the chart area
                    ch.ChartArea.Area.ForegroundColor = Color.FromArgb(240, 240, 240);
                }

                // Save the workbook to an XLSX file
                string outputPath = "MultipleChartsDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating charts:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
