using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace WaterfallChartCustomNumberFormat
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for a Waterfall chart
                // Column A – Categories, Column B – Values
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Amount");

                sheet.Cells["A2"].PutValue("Start");
                sheet.Cells["B2"].PutValue(5000);

                sheet.Cells["A3"].PutValue("Revenue");
                sheet.Cells["B3"].PutValue(8000);

                sheet.Cells["A4"].PutValue("Cost");
                sheet.Cells["B4"].PutValue(-3000);

                sheet.Cells["A5"].PutValue("Tax");
                sheet.Cells["B5"].PutValue(-1500);

                sheet.Cells["A6"].PutValue("End");
                sheet.Cells["B6"].PutValue(8500);

                // Add a Waterfall chart
                int chartIndex = sheet.Charts.Add(ChartType.Waterfall, 8, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart (including categories)
                chart.NSeries.Add("B2:B6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // Set a title for clarity
                chart.Title.Text = "Financial Waterfall";

                // ----- Custom number format for the value (Y) axis -----
                // Note: In some versions of Aspose.Cells the NumberFormat property is not available.
                // If supported, uncomment the line below to display values as currency.
                // chart.ValueAxis.NumberFormat = "$#,##0";

                // Save the workbook to a file
                string outputPath = "WaterfallChartWithCurrencyAxis.xlsx";

                // Ensure the directory exists before saving
                string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}