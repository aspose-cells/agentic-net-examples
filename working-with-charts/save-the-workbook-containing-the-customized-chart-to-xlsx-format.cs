// Title: How to save a workbook containing a customized column chart to XLSX with Aspose.Cells for .NET
// Common Searches: asp.net c# save workbook with column chart to xlsx using aspose.cells | example code to export a customized chart to an Excel file with Aspose.Cells | how to add titles and style to a column chart and save as xlsx in C# | asp.net create chart, set axis titles, apply style, then workbook.Save in Aspose.Cells | save workbook with chart to xlsx without losing formatting Aspose.Cells C#
// Tags: Aspose.Cells workbook.Save to XLSX | Aspose.Cells create column chart | Aspose.Cells chart customization C# | Aspose.Cells add NSeries with categories | Aspose.Cells set chart titles and style

using System;
using Aspose.Cells;
using Aspose.Cells.Charts; // Required for Chart and ChartType

namespace AsposeCellsChartSaveExample
{
    // The example creates a new Workbook, fills it with month and sales data, adds a column chart, customizes the chart title, axis titles, and style, and then saves the workbook as 'CustomizedChartWorkbook.xlsx' using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output file path
            string outputPath = "CustomizedChartWorkbook.xlsx";

            try
            {
                // 1. Create a new workbook
                Workbook workbook = new Workbook();

                // 2. Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // 3. Populate sample data for the chart
                worksheet.Cells["A1"].PutValue("Month");
                worksheet.Cells["B1"].PutValue("Sales");

                string[] months = { "Jan", "Feb", "Mar", "Apr", "May" };
                double[] sales = { 1200.5, 1500.0, 1100.75, 1800.25, 1600.0 };

                for (int i = 0; i < months.Length; i++)
                {
                    worksheet.Cells[i + 1, 0].PutValue(months[i]); // Column A
                    worksheet.Cells[i + 1, 1].PutValue(sales[i]); // Column B
                }

                // 4. Add a column chart to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 7, 0, 22, 7);
                Chart chart = worksheet.Charts[chartIndex];

                // 5. Customize the chart
                chart.Title.Text = "Monthly Sales Overview";
                chart.CategoryAxis.Title.Text = "Month";
                chart.ValueAxis.Title.Text = "Sales (USD)";

                // Add data series (B2:B6) with categories (A2:A6)
                chart.NSeries.Add("B2:B6", true);

                // Apply a predefined style (built‑in style index 2)
                chart.Style = 2;

                // 6. Save the workbook to XLSX format
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook with customized chart saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating or saving the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
