// Title: How to add a secondary value axis to a line series in a column‑line combo chart using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set line series to secondary axis in combo chart | Create column and line combo chart with separate axes using Aspose.Cells .NET | Assign secondary value axis to profit percentage series in Excel chart with Aspose.Cells | Use dynamic IsSecondaryValueAxis property in Aspose.Cells chart series C# | Add secondary axis title to line series in an Aspose.Cells workbook
// Tags: combo chart secondary axis Aspose.Cells | line series secondary value axis .NET | dynamic IsSecondaryValueAxis C# | custom axis titles Aspose.Cells chart | column line chart Excel Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ComboChartSecondaryAxisDemo
{
    // The example creates a workbook, fills it with month, sales, and profit‑percentage data, adds a column‑line combo chart, converts the profit series to a line, assigns it to a secondary value axis using a dynamic cast, sets titles for the primary and secondary axes, and saves the file as ComboChartWithSecondaryAxis.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                // Column A – Categories
                // Column B – Column series values
                // Column C – Line series values (to be plotted on secondary axis)
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["C1"].PutValue("Profit %");

                string[] months = { "Jan", "Feb", "Mar", "Apr", "May" };
                double[] sales = { 12000, 15000, 13000, 17000, 16000 };
                double[] profitPct = { 5, 7, 6, 8, 7.5 };

                for (int i = 0; i < months.Length; i++)
                {
                    int row = i + 2; // Data starts from row 2
                    sheet.Cells[row, 0].PutValue(months[i]);      // A column
                    sheet.Cells[row, 1].PutValue(sales[i]);      // B column
                    sheet.Cells[row, 2].PutValue(profitPct[i]);  // C column
                }

                // Add a Combo chart (Column + Line)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the category (X) axis data
                chart.NSeries.CategoryData = "A2:A6";

                // Add the first series (Column) – Sales
                chart.NSeries.Add("B2:B6", true);
                Series columnSeries = chart.NSeries[0];
                columnSeries.Name = "Sales";

                // Add the second series (Line) – Profit %
                chart.NSeries.Add("C2:C6", true);
                Series lineSeries = chart.NSeries[1];
                lineSeries.Name = "Profit %";

                // Change the second series type to Line
                lineSeries.Type = ChartType.Line;

                // Assign the line series to the secondary (right) value axis
                // Use dynamic to avoid compile‑time dependency on the property
                try
                {
                    dynamic dynLineSeries = lineSeries;
                    dynLineSeries.IsSecondaryValueAxis = true;
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Unable to set secondary axis on series: " + ex.Message);
                }

                // Verify that the secondary axis now exists
                bool hasSecondaryValueAxis = chart.HasAxis(AxisType.Value, false);
                Console.WriteLine("Secondary value axis created: " + hasSecondaryValueAxis);

                // Customize axes titles for clarity
                chart.CategoryAxis.Title.Text = "Month";
                chart.ValueAxis.Title.Text = "Sales (USD)";

                // Set secondary axis title if the property is available
                try
                {
                    dynamic dynChart = chart;
                    dynChart.SecondaryValueAxis.Title.Text = "Profit (%)";
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Unable to set secondary axis title: " + ex.Message);
                }

                // Save the workbook
                string outputPath = "ComboChartWithSecondaryAxis.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine("Workbook saved to " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
