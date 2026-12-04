// Title: How to bind a column chart to a cell range using Chart.SetChartDataRange in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set chart data source range from worksheet cells | use Chart.SetChartDataRange to link Excel range to a column chart in .NET | programmatically assign a data range to an Aspose.Cells chart in C# | bind month and sales data to a chart with SetChartDataRange Aspose.Cells | create a column chart with a dynamic data range using Aspose.Cells API
// Tags: Chart.SetChartDataRange API Aspose.Cells | assign data range to column chart C# | populate chart from worksheet cells Aspose.Cells | Excel chart data binding Aspose.Cells .NET | dynamic chart source range C#

using System;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartDataRangeDemo
{
    // The example creates a workbook, fills cells A1:B7 with month and sales values, adds a column chart, and uses Chart.SetChartDataRange("A1:B7", true) to bind the chart to that cell range, then sets chart and axis titles before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Register code page provider for older Excel formats (optional but recommended)
                Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate cells with sample data
                // Header row
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");

                // Data rows
                string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
                double[] sales = { 1200.5, 1500.0, 1100.75, 1800.25, 1700.0, 1600.5 };

                for (int i = 0; i < months.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(months[i]);   // Column A
                    sheet.Cells[i + 2, 1].PutValue(sales[i]);   // Column B
                }

                // 3. Add a chart to the worksheet
                // Parameters: ChartType, topRow, leftColumn, bottomRow, rightColumn
                int chartIndex = sheet.Charts.Add(ChartType.Column, 10, 0, 25, 7);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the chart's data source range using Chart.SetChartDataRange
                // The range includes both the header and data cells.
                // The second argument (true) indicates that the series are plotted vertically (by column).
                chart.SetChartDataRange("A1:B7", true);

                // Optional: Set the chart title
                chart.Title.Text = "Monthly Sales";

                // Optional: Set the category axis title (uses the first column as categories)
                chart.CategoryAxis.Title.Text = "Month";

                // Optional: Set the value axis title
                chart.ValueAxis.Title.Text = "Sales (USD)";

                // 5. Save the workbook to a file
                string outputPath = "ChartDataRangeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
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
