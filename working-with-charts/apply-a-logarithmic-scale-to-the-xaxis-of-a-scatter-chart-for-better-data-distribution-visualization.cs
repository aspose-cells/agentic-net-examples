// Title: Create a scatter chart with a logarithmic X‑axis using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set X axis to logarithmic scale for scatter chart | how to configure minimum and maximum values on a logarithmic axis in Aspose.Cells | sample code for adding a scatter chart with log‑scaled X axis in .NET | Aspose.Cells chart CategoryAxis IsLogarithmic property example | create Excel scatter plot with base 10 X axis using Aspose.Cells
// Tags: CategoryAxis IsLogarithmic Aspose.Cells | scatter chart XValues YValues Aspose.Cells | logarithmic axis MinValue MaxValue Aspose.Cells | configure chart axis titles Aspose.Cells | save workbook as Xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a new workbook, populates columns A and B with X and Y data, adds a scatter chart, enables a logarithmic scale on the X‑axis (base 10, min 1, max 100) with a visible title, sets a linear Y‑axis title, and saves the file as ScatterLogarithmic.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data for a scatter chart
            // Column A – X values, Column B – Y values
            worksheet.Cells["A1"].PutValue("X");
            worksheet.Cells["B1"].PutValue("Y");

            double[] xValues = { 1, 2, 5, 10, 20, 50, 100 };
            double[] yValues = { 10, 20, 30, 40, 50, 60, 70 };

            for (int i = 0; i < xValues.Length; i++)
            {
                // Row index is i+1 because row 0 holds headers (A2, B2, etc.)
                worksheet.Cells[i + 1, 0].PutValue(xValues[i]); // Column A
                worksheet.Cells[i + 1, 1].PutValue(yValues[i]); // Column B
            }

            // Add a scatter chart to the worksheet
            // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
            int chartIndex = worksheet.Charts.Add(ChartType.Scatter, 5, 0, 25, 15);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data source for the series.
            // For scatter charts the X and Y ranges are supplied separately.
            chart.NSeries.Add("B2:B8", true);               // Y values
            chart.NSeries[0].XValues = "A2:A8";            // X values

            // Apply a logarithmic scale to the X‑axis (CategoryAxis for scatter charts)
            Axis xAxis = chart.CategoryAxis;
            xAxis.IsLogarithmic = true;        // Enable logarithmic scaling
            xAxis.LogBase = 10;                // Base of the logarithm (optional, default is 10)
            xAxis.IsAutomaticMinValue = false; // Use explicit minimum
            xAxis.MinValue = 1;                // Minimum value on the axis
            xAxis.IsAutomaticMaxValue = false; // Use explicit maximum
            xAxis.MaxValue = 100;              // Maximum value on the axis
            xAxis.Title.Text = "Logarithmic X Axis";
            xAxis.Title.IsVisible = true;

            // Optionally, format the Y‑axis as linear (default)
            Axis yAxis = chart.ValueAxis;
            yAxis.Title.Text = "Y Axis";
            yAxis.Title.IsVisible = true;

            // Save the workbook
            string outputPath = "ScatterLogarithmic.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the scatter chart:");
            Console.WriteLine(ex.Message);
        }
    }
}
