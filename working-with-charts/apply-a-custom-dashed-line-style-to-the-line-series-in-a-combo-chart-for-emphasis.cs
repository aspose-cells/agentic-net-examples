// Title: How to apply a red dashed line style to a line series in an Excel combo chart using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set dashed border for line series in combo chart | format line series with dash pattern in Excel chart using Aspose.Cells .NET | change line series style to red dashed line in Aspose.Cells combo chart | add custom line style to line series of a column‑line combo chart in C# | Aspose.Cells apply marker and dashed line to line series in Excel workbook
// Tags: Aspose.Cells combo chart line series styling | C# set line series border dash | Excel chart custom dashed line Aspose.Cells | apply red dashed line to chart series .NET | line series marker customization Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// The example creates a workbook, fills month, sales, and target data, adds a column‑line combo chart, converts the target series to a line type, and applies a red dashed border with medium weight and circular markers to emphasize the line series before saving the file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // -------------------------------------------------
            // Populate sample data for a combo chart (Column + Line)
            // -------------------------------------------------
            // Category (Month) labels
            sheet.Cells["A1"].PutValue("Month");
            sheet.Cells["A2"].PutValue("Jan");
            sheet.Cells["A3"].PutValue("Feb");
            sheet.Cells["A4"].PutValue("Mar");
            sheet.Cells["A5"].PutValue("Apr");

            // Column series – Sales
            sheet.Cells["B1"].PutValue("Sales");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["B3"].PutValue(150);
            sheet.Cells["B4"].PutValue(180);
            sheet.Cells["B5"].PutValue(200);

            // Line series – Target
            sheet.Cells["C1"].PutValue("Target");
            sheet.Cells["C2"].PutValue(130);
            sheet.Cells["C3"].PutValue(140);
            sheet.Cells["C4"].PutValue(170);
            sheet.Cells["C5"].PutValue(210);

            // -------------------------------------------------
            // Add a Combo chart (Column + Line)
            // -------------------------------------------------
            // Parameters: chart type (initial), upper left row, upper left column, lower right row, lower right column
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
            Chart chart = sheet.Charts[chartIndex];
            chart.Title.Text = "Sales vs Target";

            // -------------------------
            // First series – Column (Sales)
            // -------------------------
            int colSeriesIdx = chart.NSeries.Add("B2:B5", true);
            Series colSeries = chart.NSeries[colSeriesIdx];
            colSeries.Name = "Sales";
            colSeries.Type = ChartType.Column; // explicit, though default

            // -------------------------
            // Second series – Line (Target)
            // -------------------------
            int lineSeriesIdx = chart.NSeries.Add("C2:C5", true);
            Series lineSeries = chart.NSeries[lineSeriesIdx];
            lineSeries.Name = "Target";
            lineSeries.Type = ChartType.Line; // change series type to line

            // -------------------------------------------------
            // Apply a custom dashed line style to the line series
            // -------------------------------------------------
            // The Border property returns a Line object that controls line formatting.
            lineSeries.Border.Style = LineType.Dash;          // Dashed line
            lineSeries.Border.Color = Color.Red;              // Emphasis colour
            lineSeries.Border.Weight = WeightType.MediumLine; // Visible line weight

            // Optional: enhance visibility with markers
            lineSeries.Marker.MarkerStyle = ChartMarkerType.Circle;
            // Size property may not be available in older versions; omit if not supported
            // lineSeries.Marker.Size = 7;
            lineSeries.Marker.ForegroundColor = Color.Red;
            lineSeries.Marker.BackgroundColor = Color.White;

            // -------------------------------------------------
            // Save the workbook
            // -------------------------------------------------
            string outputPath = "ComboChartWithDashedLine.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
