// Title: Set data label shape to rounded rectangle for a line chart with Aspose.Cells in C#
// Common Searches: Aspose.Cells C# line chart data label shape rounded rectangle example | how to apply rounded rectangle shape to chart data labels using Aspose.Cells .NET | C# code to change data label shape type in an Aspose.Cells line chart | customize data label appearance in Aspose.Cells line chart C# | Aspose.Cells set DataLabels.ShapeType to RoundRect for line series
// Tags: DataLabels.ShapeType RoundRect usage in Aspose.Cells | custom chart data label shape C# Aspose.Cells | line series label formatting Aspose.Cells .NET | rounded rectangle data label Aspose.Cells chart | Aspose.Cells chart label appearance customization

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AsposeCellsLineChartDataLabelShape
{
    // The sample creates a workbook, adds sales data, inserts a line chart, enables data labels for the series, sets the data label shape to a rounded rectangle, positions the labels above the points, and saves the file as an .xlsx workbook using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the line chart
                worksheet.Cells["A1"].PutValue("Month");
                worksheet.Cells["B1"].PutValue("Sales");

                worksheet.Cells["A2"].PutValue("Jan");
                worksheet.Cells["A3"].PutValue("Feb");
                worksheet.Cells["A4"].PutValue("Mar");
                worksheet.Cells["A5"].PutValue("Apr");

                worksheet.Cells["B2"].PutValue(120);
                worksheet.Cells["B3"].PutValue(150);
                worksheet.Cells["B4"].PutValue(180);
                worksheet.Cells["B5"].PutValue(200);

                // Add a line chart to the worksheet
                int chartIndex = worksheet.Charts.Add(ChartType.Line, 7, 0, 25, 15);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:B5", true);          // Values
                chart.NSeries.CategoryData = "A2:A5";     // Categories (X‑axis)

                // Access the first series (there is only one)
                Series series = chart.NSeries[0];

                // Enable data labels and set the shape type to rounded rectangle
                series.DataLabels.ShowValue = true;
                series.DataLabels.ShapeType = DataLabelShapeType.RoundRect;

                // Optional: adjust label position if desired
                series.DataLabels.Position = LabelPositionType.Above;

                // Save the workbook
                string outputPath = "LineChartDataLabelsRoundedRect.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Data label shape type set to Rounded Rectangle for the line chart.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
