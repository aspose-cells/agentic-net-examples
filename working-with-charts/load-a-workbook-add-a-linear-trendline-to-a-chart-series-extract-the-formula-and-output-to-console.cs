// Title: Create a column chart, add a linear trendline, and read its equation with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add linear trendline to column chart and get equation | how to retrieve trendline formula from an Aspose.Cells chart in .NET | programmatically calculate chart to display trendline data label using Aspose.Cells | extract linear regression equation from a chart series with Aspose.Cells C# | save workbook with trendline equation displayed using Aspose.Cells
// Tags: linear trendline addition Aspose.Cells | trendline equation extraction C# | chart calculation for data labels Aspose.Cells | column chart with regression line .NET | workbook save with trendline label Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// The example creates a new workbook, fills columns A and B with sample X/Y data, adds a column chart, inserts a linear trendline for the first series, enables equation display, forces chart calculation, reads the generated equation from the trendline's data label, prints it to the console, and saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data (X values in column A, Y values in column B)
            sheet.Cells["A1"].PutValue("X");
            sheet.Cells["B1"].PutValue("Y");
            for (int i = 2; i <= 6; i++)
            {
                // X = 1,2,3,4,5
                sheet.Cells[$"A{i}"].PutValue(i - 1);
                // Y = 2*X + 3 (linear relationship)
                sheet.Cells[$"B{i}"].PutValue(2 * (i - 1) + 3);
            }

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data source for the chart
            chart.NSeries.Add("B2:B6", true);          // Y values
            chart.NSeries.CategoryData = "A2:A6";      // X values

            // Add a linear trendline to the first series
            int trendlineIndex = chart.NSeries[0].TrendLines.Add(TrendlineType.Linear);
            Trendline trendline = chart.NSeries[0].TrendLines[trendlineIndex];

            // Display the equation on the chart (the equation will appear as a data label)
            trendline.DisplayEquation = true;
            trendline.DisplayRSquared = false;

            // Force calculation of the chart so that the data label (equation) is generated
            chart.Calculate();

            // Extract the equation text from the trendline's data label
            string equation = trendline.DataLabels.Text;

            Console.WriteLine("Linear Trendline Equation: " + equation);

            // Save the workbook (optional, to verify the chart visually)
            workbook.Save("TrendlineExample.xlsx", SaveFormat.Xlsx);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
