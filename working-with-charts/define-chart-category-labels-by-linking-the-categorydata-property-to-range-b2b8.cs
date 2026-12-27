using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartCategoryDataDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data (values in column A, categories in column B)
            // Category labels will be placed in B2:B8 as required by the task
            sheet.Cells["A1"].PutValue("Value");
            sheet.Cells["B1"].PutValue("Category");

            // Fill values (A2:A8) and category labels (B2:B8)
            for (int i = 2; i <= 8; i++)
            {
                sheet.Cells[$"A{i}"].PutValue(i * 10);               // Example numeric data
                sheet.Cells[$"B{i}"].PutValue($"Label {i - 1}");   // Category label
            }

            // Add a column chart to the worksheet
            // Parameters: type, topRow, leftColumn, bottomRow, rightColumn
            int chartIndex = sheet.Charts.Add(ChartType.Column, 10, 0, 25, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the series data range (values from A2:A8)
            // The second parameter 'true' indicates that the series are plotted vertically
            chart.NSeries.Add("A2:A8", true);

            // Link the category axis labels to the range B2:B8
            chart.NSeries.CategoryData = "B2:B8";

            // Optional: give the series a name
            chart.NSeries[0].Name = "Sample Series";

            // Save the workbook to a file
            string outputPath = "ChartCategoryDataDemo.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Chart CategoryData is set to: {chart.NSeries.CategoryData}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while saving the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}