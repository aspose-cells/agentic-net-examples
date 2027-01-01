using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Define input and output file names
        const string inputFile = "input.xlsx";
        const string outputFile = "ChartReport.xlsx";

        // Verify that the input file exists
        if (!File.Exists(inputFile))
        {
            Console.WriteLine($"Error: Input file \"{inputFile}\" was not found.");
            return;
        }

        try
        {
            // Load the workbook from the input file
            Workbook workbook = new Workbook(inputFile);

            // Iterate through each worksheet in the workbook
            foreach (Worksheet worksheet in workbook.Worksheets)
            {
                // Iterate through each chart on the worksheet
                for (int chartIndex = 0; chartIndex < worksheet.Charts.Count; chartIndex++)
                {
                    Chart chart = worksheet.Charts[chartIndex];

                    // ----- Begin chart modifications -----

                    // Update the chart title
                    chart.Title.Text = $"Updated {chart.Type} Chart";
                    chart.Title.Font.IsBold = true;
                    chart.Title.Font.Size = 14;

                    // Ensure the legend is visible and positioned at the bottom
                    chart.ShowLegend = true;
                    chart.Legend.Position = LegendPositionType.Bottom;
                    chart.Legend.IsOverLay = false;

                    // Apply a built‑in style (style index 2 is commonly used)
                    chart.Style = 2;

                    // Change the chart type to Column if it is not already a Column chart
                    if (chart.Type != ChartType.Column)
                    {
                        chart.Type = ChartType.Column;
                    }

                    // Optionally, reset the data range to its current range to force a refresh
                    // (uncomment the following line if you need to re‑apply the range)
                    // chart.SetChartDataRange(chart.GetChartDataRange(), true);

                    // Give the chart object a meaningful name
                    chart.ChartObject.Name = $"Chart_{chartIndex + 1}";

                    // ----- End chart modifications -----
                }
            }

            // Save the modified workbook to the specified output file
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved as \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
        }
    }
}