using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCells3DRotationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the column chart.
                // Header row.
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Value");

                // Sample data rows.
                string[] categories = { "Q1", "Q2", "Q3", "Q4" };
                double[] values = { 120.5, 150.0, 98.75, 180.25 };

                for (int i = 0; i < categories.Length; i++)
                {
                    worksheet.Cells[i + 1, 0].PutValue(categories[i]); // Column A
                    worksheet.Cells[i + 1, 1].PutValue(values[i]);    // Column B
                }

                // Add a 3‑D column chart.
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column.
                int chartIndex = worksheet.Charts.Add(ChartType.Column3D, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart.
                // Series values (Y) are in B2:B5, categories (X) are in A2:A5.
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Enable 3‑D rotation and set the elevation angle to 30 degrees.
                // RotationAngle is optional; here we set it to 45 degrees for better visual effect.
                chart.RotationAngle = 45;   // Rotation around the vertical axis.
                chart.Elevation = 30;       // Elevation angle (tilt) of the chart.

                // Optional: give the chart a title.
                chart.Title.Text = "3‑D Column Chart with Elevation 30°";

                // Save the workbook to a file.
                string outputPath = "3DRotationColumnChart.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Chart type: {chart.Type}");
                Console.WriteLine($"RotationAngle: {chart.RotationAngle} degrees");
                Console.WriteLine($"Elevation: {chart.Elevation} degrees");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred while creating the 3‑D column chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}