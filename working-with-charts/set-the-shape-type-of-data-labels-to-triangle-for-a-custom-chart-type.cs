// Title: Set a triangle‑style data label shape for a custom radar chart with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set data label shape to triangle on a radar chart | How to apply a triangle‑like DataLabelShapeType to chart series in Aspose.Cells | Using DataLabelShapeType.WedgeRectCallout as triangle substitute in Aspose.Cells charts | Enable value and category names with custom data label shape in Aspose.Cells .NET | Save a workbook with a radar chart that has triangle‑style data labels using Aspose.Cells
// Tags: Aspose.Cells chart data label shape configuration | DataLabelShapeType enum triangle workaround | Radar chart series label formatting C# | WedgeRectCallout shape for data labels Aspose.Cells | Export workbook with custom chart to XLSX using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace SetDataLabelShapeToTriangle
{
    // Creates a new workbook, adds a radar chart with sample sales data, enables data labels showing values and categories, sets the DataLabelShapeType to WedgeRectCallout to emulate a triangle shape, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook.
            Workbook workbook = new Workbook();

            // Access the first worksheet.
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the chart.
            // Category column.
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["A2"].PutValue("Q1");
            sheet.Cells["A3"].PutValue("Q2");
            sheet.Cells["A4"].PutValue("Q3");
            sheet.Cells["A5"].PutValue("Q4");

            // Value column.
            sheet.Cells["B1"].PutValue("Sales");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["B3"].PutValue(150);
            sheet.Cells["B4"].PutValue(180);
            sheet.Cells["B5"].PutValue(200);

            // Add a custom chart type – Radar chart (as an example of a non‑standard chart).
            int chartIndex = sheet.Charts.Add(ChartType.Radar, 7, 0, 25, 15);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart.
            chart.NSeries.Add("B2:B5", true);          // Values
            chart.NSeries.CategoryData = "A2:A5";     // Categories

            // Enable data labels for the first series.
            Series series = chart.NSeries[0];
            series.DataLabels.ShowValue = true;       // Show the numeric value.
            series.DataLabels.ShowCategoryName = true; // Show the category name.

            // --------------------------------------------------------------
            // Set the shape type of the data labels.
            // --------------------------------------------------------------
            // The DataLabelShapeType enum does not contain a direct "Triangle"
            // entry. The closest geometric representation is a wedge‑style callout,
            // which visually resembles a triangle. We therefore use
            // DataLabelShapeType.WedgeRectCallout.
            // If a true triangle shape becomes available in a future SDK version,
            // replace the enum value accordingly.
            series.DataLabels.ShapeType = DataLabelShapeType.WedgeRectCallout;

            Console.WriteLine($"DataLabels.ShapeType set to: {series.DataLabels.ShapeType}");

            // Save the workbook to an XLSX file.
            string outputPath = "CustomChartWithTriangleDataLabels.xlsx";
            workbook.Save(outputPath);

            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}
