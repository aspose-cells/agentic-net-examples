using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsDataLabelsNumberFormatLinked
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

                // Populate sample data for the chart
                // Category labels
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                // Values for the series
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(1500);
                sheet.Cells["B3"].PutValue(2300);
                sheet.Cells["B4"].PutValue(1800);
                sheet.Cells["B5"].PutValue(2100);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the series (values) and categories
                chart.NSeries.Add("B2:B5", true);          // Values
                chart.NSeries.CategoryData = "A2:A5";     // Categories

                // Access the first (and only) series
                Series firstSeries = chart.NSeries[0];

                // Enable number format linking for data labels of the first series
                // This binds the number format of the data labels to the source cells
                firstSeries.DataLabels.NumberFormatLinked = true;

                // Optionally show the data labels so the effect can be seen
                firstSeries.DataLabels.ShowValue = true;

                // Save the workbook to a file
                string outputPath = "DataLabelsNumberFormatLinkedDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("DataLabels.NumberFormatLinked is set to true for the first series.");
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