// Title: Generate a column chart and set its series colors to the workbook’s Accent 5 theme using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# how to use Accent5 theme colors for chart series | set monochromatic palette5 colors on a column chart with Aspose.Cells | apply workbook theme colors to chart series programmatically in .NET | change chart series colors to theme Accent5 using ChangeColors method | create column chart with theme-based series colors in Aspose.Cells
// Tags: chart series color theming with Aspose.Cells | chart palette5 application via Aspose.Cells API | column chart series color customization .NET | workbook theme driven chart coloring | Aspose.Cells example for chart color palettes

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a new workbook, fills it with sample sales data, adds a column chart, defines the data and category ranges, and then calls ChangeColors with ChartColorPaletteType.MonochromaticPalette5 to apply the workbook's Accent 5 theme colors to all series before saving the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            sheet.Cells["A1"].PutValue("Month");
            sheet.Cells["B1"].PutValue("Sales 2023");
            sheet.Cells["C1"].PutValue("Sales 2024");

            sheet.Cells["A2"].PutValue("Jan");
            sheet.Cells["A3"].PutValue("Feb");
            sheet.Cells["A4"].PutValue("Mar");
            sheet.Cells["A5"].PutValue("Apr");

            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["B3"].PutValue(150);
            sheet.Cells["B4"].PutValue(130);
            sheet.Cells["B5"].PutValue(170);

            sheet.Cells["C2"].PutValue(140);
            sheet.Cells["C3"].PutValue(160);
            sheet.Cells["C4"].PutValue(150);
            sheet.Cells["C5"].PutValue(180);

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the series (including both series)
            chart.NSeries.Add("B2:C5", true);
            // Set the category (X‑axis) data
            chart.NSeries.CategoryData = "A2:A5";

            // Apply the Accent5 monochromatic palette to all series
            // This uses the workbook's theme Accent5 colors (dark to light gradient)
            chart.NSeries.ChangeColors(ChartColorPaletteType.MonochromaticPalette5);

            // Optional: give the chart a title
            chart.Title.Text = "Monthly Sales Comparison";

            // Save the workbook
            string outputPath = "ChartWithAccent5Colors.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
