// Title: Label chart points below average as "Low" using LINQ in Aspose.Cells for .NET (C#)
// Common Searches: how to change data label text for specific points in an Aspose.Cells column chart using C# | using LINQ to find chart points with values lower than the series average in Aspose.Cells | set custom label "Low" for low-valued points in an Aspose.Cells chart programmatically | Aspose.Cells C# calculate average of a chart series and modify point labels | apply red bold formatting to data labels of low points in an Aspose.Cells chart
// Tags: LINQ chart point selection Aspose.Cells | custom data label text Aspose.Cells | format low-value chart labels C# | calculate series average Aspose.Cells | column chart label styling Aspose.Cells

using System;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace AsposeCellsLinqLowLabels
{
    // The example creates a workbook, populates category and numeric columns, adds a column chart, computes the average Y‑value of the series with LINQ, selects points whose values are below that average, and updates each selected point's data label to the custom text "Low" with bold red formatting before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data
                // Column A – Category names
                // Column B – Numeric values
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Value");
                cells["A2"].PutValue("A");
                cells["A3"].PutValue("B");
                cells["A4"].PutValue("C");
                cells["A5"].PutValue("D");
                cells["A6"].PutValue("E");

                cells["B2"].PutValue(12);
                cells["B3"].PutValue(25);
                cells["B4"].PutValue(8);
                cells["B5"].PutValue(30);
                cells["B6"].PutValue(15);

                // Add a column chart that uses the data range B2:B6 for values and A2:A6 for categories
                int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 25, 12);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // Ensure the chart is calculated so that points are populated
                chart.Calculate();

                // Get the first series (there is only one)
                Series series = chart.NSeries[0];
                ChartPointCollection points = series.Points;

                // Compute the average of the Y values using LINQ (cast to double if necessary)
                double average = points
                    .OfType<ChartPoint>()
                    .Select(p => Convert.ToDouble(p.YValue))
                    .Average();

                Console.WriteLine($"Average value: {average}");

                // Select points whose Y value is below the average
                var lowPoints = points
                    .OfType<ChartPoint>()
                    .Where(p => Convert.ToDouble(p.YValue) < average);

                // Set the data label of each low point to "Low"
                foreach (ChartPoint point in lowPoints)
                {
                    // Ensure data labels are visible
                    point.DataLabels.ShowValue = false; // hide the original numeric value
                    point.DataLabels.ShowCategoryName = false;
                    point.DataLabels.ShowSeriesName = false;

                    // Set custom text
                    point.DataLabels.Text = "Low";

                    // Format the label (bold and red)
                    point.DataLabels.Font.IsBold = true;
                    point.DataLabels.Font.Color = Color.Red;
                }

                // Save the workbook
                string outputPath = "LabeledLowPoints.xlsx";

                // Ensure the directory exists (prevent FileNotFoundException)
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
