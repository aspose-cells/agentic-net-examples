using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace PieChartExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // Step 1: Populate source data (A1:A5) in the first worksheet
                // -------------------------------------------------
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Example numeric data for the pie chart
                dataSheet.Cells["A1"].PutValue(30);
                dataSheet.Cells["A2"].PutValue(20);
                dataSheet.Cells["A3"].PutValue(15);
                dataSheet.Cells["A4"].PutValue(25);
                dataSheet.Cells["A5"].PutValue(10);

                // -------------------------------------------------
                // Step 2: Add a new worksheet that will host the chart
                // -------------------------------------------------
                Worksheet chartSheet = workbook.Worksheets.Add("PieChart");

                // -------------------------------------------------
                // Step 3: Insert a pie chart on the new worksheet
                // -------------------------------------------------
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = chartSheet.Charts.Add(ChartType.Pie, 5, 0, 20, 5);
                Chart pieChart = chartSheet.Charts[chartIndex];

                // Set the data range for the pie chart.
                // The range is taken from the "Data" sheet (A1:A5).
                // Use the full sheet reference to avoid ambiguity.
                pieChart.NSeries.Add("'Data'!A1:A5", true);

                // Optional: set a title for the chart
                pieChart.Title.Text = "Sample Pie Chart";

                // Optional: display data labels (show percentages)
                pieChart.NSeries[0].DataLabels.ShowPercentage = true;

                // -------------------------------------------------
                // Step 4: Save the workbook
                // -------------------------------------------------
                string outputPath = "PieChartExample.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pie chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}