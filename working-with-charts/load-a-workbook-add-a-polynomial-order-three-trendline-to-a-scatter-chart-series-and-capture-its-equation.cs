// Title: Add a third‑order polynomial trendline to a scatter chart and extract its equation using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add polynomial trendline to a scatter chart | How to display and read the equation of a trendline in Aspose.Cells | Capture polynomial trendline formula programmatically with Aspose.Cells .NET | Set the order of a polynomial trendline in an Aspose.Cells chart series | Retrieve trendline DataLabels text after chart.Calculate in Aspose.Cells
// Tags: Aspose.Cells polynomial degree 3 trendline | extract chart series trendline formula | set trendline order property Aspose.Cells | chart.Calculate generate data labels | retrieve DataLabels.Text trendline Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace TrendlineEquationDemo
{
    // The example creates a workbook, populates X/Y data, adds a scatter chart, inserts a third‑order polynomial trendline on the first series, enables equation display, forces chart calculation, reads the equation from the trendline's DataLabels.Text, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook (if you have an existing file, change the path accordingly)
            // For this demo we will create a new workbook from scratch.
            string outputPath = "TrendlineEquationDemo.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and fill it with sample X/Y data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header
                sheet.Cells["A1"].PutValue("X");
                sheet.Cells["B1"].PutValue("Y");

                // Sample data (you can replace this with your own data)
                double[] xValues = { 1, 2, 3, 4, 5, 6, 7, 8, 9, 10 };
                double[] yValues = { 2.3, 4.1, 6.5, 9.0, 12.2, 15.8, 20.1, 25.0, 30.5, 36.7 };

                for (int i = 0; i < xValues.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(xValues[i]); // Column A (X)
                    sheet.Cells[i + 2, 1].PutValue(yValues[i]); // Column B (Y)
                }

                // ------------------------------------------------------------
                // 2. Add a Scatter chart and bind the data series
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Scatter, 15, 0, 30, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Add the series: Y values are the primary data source,
                // X values are set via the XValues property.
                chart.NSeries.Add("B2:B11", true); // Y values
                chart.NSeries[0].XValues = "A2:A11"; // X values
                chart.NSeries[0].Name = "Sample Data";

                // ------------------------------------------------------------
                // 3. Add a polynomial trendline of order 3 to the first series
                // ------------------------------------------------------------
                // TrendlineType.Polynomial creates a polynomial trendline.
                // The overload that accepts a name is optional; we use the one without a name.
                int trendlineIdx = chart.NSeries[0].TrendLines.Add(TrendlineType.Polynomial);
                Trendline trendline = chart.NSeries[0].TrendLines[trendlineIdx];

                // Set the order (degree) of the polynomial to 3
                trendline.Order = 3;

                // Enable the display of the equation (and optionally R‑squared)
                trendline.DisplayEquation = true;
                trendline.DisplayRSquared = false; // set true if you also want R²

                // Optional: give the trendline a friendly name
                trendline.Name = "3rd Order Polynomial";

                // ------------------------------------------------------------
                // 4. Force chart calculation so that the trendline data labels are generated
                // ------------------------------------------------------------
                chart.Calculate();

                // ------------------------------------------------------------
                // 5. Capture the equation text from the trendline's data label
                // ------------------------------------------------------------
                // After calculation the equation appears in the DataLabels of the trendline.
                // The Text property of DataLabels holds the full label (equation and/or R²).
                string equation = trendline.DataLabels.Text;

                // If you only want the equation part and R² is also displayed,
                // you may need to split the string. Here we simply output what we have.
                Console.WriteLine("Captured Trendline Equation:");
                Console.WriteLine(equation);

                // ------------------------------------------------------------
                // 6. Save the workbook (so you can view the chart in Excel)
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be printed to the console.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
