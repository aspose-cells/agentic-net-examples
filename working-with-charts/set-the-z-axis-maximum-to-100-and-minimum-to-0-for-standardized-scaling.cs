using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for a 3‑D chart
            // Category (X) values
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["A4"].PutValue("C");

            // Series 1 (Y) values
            sheet.Cells["B1"].PutValue("Series 1");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(30);

            // Series 2 (Z) values – these will be represented on the Z axis in a 3‑D chart
            sheet.Cells["C1"].PutValue("Series 2");
            sheet.Cells["C2"].PutValue(5);
            sheet.Cells["C3"].PutValue(15);
            sheet.Cells["C4"].PutValue(25);

            // Add a 3‑D column chart (Column3D) to the worksheet
            // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
            int chartIndex = sheet.Charts.Add(ChartType.Column3D, 6, 0, 25, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data source for the chart.
            chart.NSeries.Add("B2:C4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Access the series (Z) axis of the 3‑D chart
            Axis depthAxis = chart.SeriesAxis;

            // Disable automatic scaling so we can set explicit min/max values
            depthAxis.IsAutomaticMinValue = false;
            depthAxis.IsAutomaticMaxValue = false;

            // Set the desired minimum and maximum for standardized scaling
            depthAxis.MinValue = 0;
            depthAxis.MaxValue = 100;

            // Save the workbook to an XLSX file
            string outputPath = "ZAxisScalingDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            Console.WriteLine("Z axis minimum set to 0 and maximum set to 100.");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}