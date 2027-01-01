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
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data: months and two sales series
            sheet.Cells["A1"].PutValue("Month");
            sheet.Cells["B1"].PutValue("Sales 2023");
            sheet.Cells["C1"].PutValue("Sales 2024");

            string[] months = { "Jan", "Feb", "Mar", "Apr", "May" };
            double[] sales2023 = { 12000, 15000, 13000, 17000, 16000 };
            double[] sales2024 = { 14000, 16000, 15000, 18000, 17500 };

            for (int i = 0; i < months.Length; i++)
            {
                sheet.Cells[i + 1, 0].PutValue(months[i]);          // Column A – Category
                sheet.Cells[i + 1, 1].PutValue(sales2023[i]);      // Column B – Series 1
                sheet.Cells[i + 1, 2].PutValue(sales2024[i]);      // Column C – Series 2
            }

            // Add a column chart to the worksheet
            int chartIdx = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
            Chart chart = sheet.Charts[chartIdx];

            // Define the data range for the series and the category axis
            chart.NSeries.Add("B2:C6", true);   // Series data (two columns)
            chart.NSeries.CategoryData = "A2:A6"; // Category labels

            // Apply a custom monochromatic palette to **all** series in the chart
            // Here we use MonochromaticPalette5 (accent5 gradient, dark to light)
            chart.NSeries.ChangeColors(ChartColorPaletteType.MonochromaticPalette5);

            // Optional: set a chart title
            chart.Title.Text = "Monthly Sales Comparison";

            // Save the workbook to a file
            string outputPath = "CustomPaletteChart.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}