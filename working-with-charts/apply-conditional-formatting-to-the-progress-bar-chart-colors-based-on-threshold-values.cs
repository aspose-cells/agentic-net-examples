using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

class Program
{
    static void Main()
    {
        // Path to the output Excel file
        const string outputPath = "ProgressBarConditionalFormatting.xlsx";

        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Sample data: categories and progress values (0-100)
            string[] categories = { "Task A", "Task B", "Task C", "Task D", "Task E" };
            int[] progressValues = { 30, 65, 85, 45, 95 };

            // Populate the worksheet with the data
            for (int i = 0; i < categories.Length; i++)
            {
                cells[i, 0].PutValue(categories[i]);      // Column A: Category
                cells[i, 1].PutValue(progressValues[i]); // Column B: Progress value
            }

            // Add a column chart (acts as a progress bar)
            int chartIndex = sheet.Charts.Add(ChartType.Column, 1, 3, 15, 13);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data source for the chart (values only)
            chart.NSeries.Add("B1:B5", true);
            // Use the categories as the X axis labels
            chart.NSeries.CategoryData = "A1:A5";

            // Optional: make the chart look like a progress bar
            chart.Title.Text = "Progress Overview";
            chart.ShowDataTable = false;                     // Hide data table
            chart.Legend.Position = LegendPositionType.Bottom;

            // Define threshold values
            const int redThreshold = 50;      // 0 - 50  => Red
            const int yellowThreshold = 80;   // 51 - 80 => Yellow
            // Above 80 => Green

            // Apply colors to each data point based on its value
            Series series = chart.NSeries[0];
            for (int i = 0; i < series.Points.Count; i++)
            {
                // Retrieve the underlying cell value for this point
                double pointValue = Convert.ToDouble(cells[i, 1].Value);

                // Determine the fill color based on thresholds
                Color fillColor = pointValue <= redThreshold
                    ? Color.Red
                    : pointValue <= yellowThreshold
                        ? Color.Yellow
                        : Color.Green;

                // Apply the fill color to the bar
                series.Points[i].Area.ForegroundColor = fillColor;
            }

            // Show the value as a data label for all points
            series.DataLabels.ShowValue = true;

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}