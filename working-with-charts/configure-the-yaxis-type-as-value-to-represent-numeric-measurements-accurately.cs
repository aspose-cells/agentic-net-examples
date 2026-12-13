// Title: Set the Y‑axis to a numeric value axis in an Aspose.Cells column chart using C#
// Common Searches: C# Aspose.Cells how to configure chart Y axis as numeric value axis | Aspose.Cells column chart set Y axis automatic scaling C# | Set chart value axis type to Value in Aspose.Cells .NET | Disable logarithmic scaling on Y axis with Aspose.Cells C# | Aspose.Cells chart display unit none for Y axis example
// Tags: Aspose.Cells chart value axis numeric scaling | C# configure chart Y axis automatic range | Aspose.Cells column chart disable logarithmic axis | Aspose.Cells set Y axis display unit none | Aspose.Cells set axis CategoryType AutomaticScale

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ConfigureYAxisAsValue
{
    // Creates a workbook with sample data, adds a column chart, and explicitly configures the chart's Y (value) axis to use numeric scaling by setting CategoryType to AutomaticScale, disabling logarithmic scaling, and enabling automatic min/max and unit values before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data (numeric measurements)
            // Column A – Categories (e.g., months)
            sheet.Cells["A1"].PutValue("Month");
            sheet.Cells["A2"].PutValue("Jan");
            sheet.Cells["A3"].PutValue("Feb");
            sheet.Cells["A4"].PutValue("Mar");
            sheet.Cells["A5"].PutValue("Apr");

            // Column B – Numeric values (e.g., sales)
            sheet.Cells["B1"].PutValue("Sales");
            sheet.Cells["B2"].PutValue(1200);
            sheet.Cells["B3"].PutValue(1500);
            sheet.Cells["B4"].PutValue(1800);
            sheet.Cells["B5"].PutValue(2100);

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data source for the chart
            // Category (X) data comes from A2:A5, values (Y) from B2:B5
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries.CategoryData = "A2:A5";

            // ------------------------------------------------------------
            // Configure the Y‑axis (value axis) to be of type "Value"
            // ------------------------------------------------------------
            // The ValueAxis is already a numeric axis, but we explicitly
            // ensure it treats data as numeric values by setting its
            // CategoryType to AutomaticScale (the default numeric mode).
            Axis yAxis = chart.ValueAxis;

            // Force the axis to use numeric scaling
            yAxis.CategoryType = CategoryType.AutomaticScale;

            // Optional: make sure the axis is not logarithmic and let it
            // automatically determine min/max/major unit values.
            yAxis.IsLogarithmic = false;
            yAxis.IsAutomaticMinValue = true;
            yAxis.IsAutomaticMaxValue = true;
            yAxis.IsAutomaticMajorUnit = true;
            yAxis.IsAutomaticMinorUnit = true;

            // You can also set a display unit if the numbers are large.
            // Here we keep it as None to show the raw values.
            yAxis.DisplayUnit = DisplayUnitType.None;
            yAxis.IsDisplayUnitLabelShown = false;

            // Save the workbook to an XLSX file
            string outputPath = "YAxisAsValue.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
    }
}
