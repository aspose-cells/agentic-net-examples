using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DisableDataLabelWrappingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(15000);
                sheet.Cells["B3"].PutValue(20000);
                sheet.Cells["B4"].PutValue(18000);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Access the DataLabels of the first series
                DataLabels dataLabels = chart.NSeries[0].DataLabels;

                // Enable data labels to be shown
                dataLabels.ShowValue = true;

                // Disable text wrapping for the data labels
                dataLabels.IsTextWrapped = false;

                // Optional: set a long custom text to demonstrate that wrapping is disabled
                dataLabels.Text = "This is a very long data label text that would normally wrap if wrapping were enabled.";

                // Save the workbook to a file
                string outputPath = "ChartWithNoDataLabelWrapping.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Data label text wrapping has been disabled (IsTextWrapped = false).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}