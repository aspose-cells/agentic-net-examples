using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            using (Workbook workbook = new Workbook())
            {
                Worksheet sheet = workbook.Worksheets[0];

                // Populate the worksheet with sample sales data
                // Header row
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");

                // Data rows
                string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
                double[] sales = { 15000, 18000, 12000, 21000, 17000, 19000 };

                for (int i = 0; i < months.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(months[i]);   // Column A (0‑based index)
                    sheet.Cells[i + 2, 1].PutValue(sales[i]);   // Column B (1‑based index)
                }

                // Add a column chart to the worksheet
                // Parameters: ChartType, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 10, 0, 25, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                // Series values (Y‑axis) are in B2:B7, categories (X‑axis) are in A2:A7
                chart.NSeries.Add("B2:B7", true);
                chart.NSeries.CategoryData = "A2:A7";

                // Optional: set chart title and axis titles
                chart.Title.Text = "Monthly Sales";
                chart.Title.IsVisible = true;   // Correct property to show the title

                chart.ValueAxis.Title.Text = "Sales (USD)";
                chart.CategoryAxis.Title.Text = "Month";

                // Save the workbook with the chart
                string outputPath = "SalesChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}