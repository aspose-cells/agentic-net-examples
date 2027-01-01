// Title: Create a reusable chart template with custom data label settings and apply it to another chart using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy data label formatting from one chart to another | Create chart template with predefined data labels in Aspose.Cells .NET | Apply custom data label properties programmatically to Excel charts using Aspose.Cells | Reuse data label settings across multiple charts with Aspose.Cells for .NET | Set custom font and position for chart data labels in Aspose.Cells C#
// Tags: chart template creation with Aspose.Cells | custom data label formatting Aspose.Cells | copy data label properties between charts C# | apply data label template to Excel chart .NET | column chart data label settings Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartTemplateDemo
{
    // The example builds a workbook that serves as a chart template, configures data label properties (value, category name, position, font style, background, separator, number format) on the template series, saves it, then creates a second workbook with different data, adds a new column chart, and copies the template's data label settings to the new chart's series via a helper method before saving the result.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // Step 1: Create a workbook that will serve as the chart template
                // ------------------------------------------------------------
                Workbook templateWb = new Workbook();
                Worksheet templateWs = templateWb.Worksheets[0];

                // Populate sample data for the template chart
                templateWs.Cells["A1"].PutValue("Category");
                templateWs.Cells["A2"].PutValue("A");
                templateWs.Cells["A3"].PutValue("B");
                templateWs.Cells["A4"].PutValue("C");
                templateWs.Cells["A5"].PutValue("D");

                templateWs.Cells["B1"].PutValue("Value");
                templateWs.Cells["B2"].PutValue(10);
                templateWs.Cells["B3"].PutValue(20);
                templateWs.Cells["B4"].PutValue(30);
                templateWs.Cells["B5"].PutValue(40);

                // Add a chart that will become the template
                int tmplChartIdx = templateWs.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart tmplChart = templateWs.Charts[tmplChartIdx];

                // Set the data range for the template chart
                tmplChart.NSeries.Add("B2:B5", true);
                tmplChart.NSeries.CategoryData = "A2:A5";

                // ------------------------------------------------------------
                // Step 2: Define the desired DataLabel settings on the template
                // ------------------------------------------------------------
                Series tmplSeries = tmplChart.NSeries[0];
                DataLabels tmplDataLabels = tmplSeries.DataLabels;

                tmplDataLabels.ShowValue = true;
                tmplDataLabels.ShowCategoryName = true;
                tmplDataLabels.Position = LabelPositionType.InsideEnd;
                tmplDataLabels.Font.Color = Color.DarkBlue;
                tmplDataLabels.Font.Size = 10;
                tmplDataLabels.Font.IsBold = true;
                tmplDataLabels.BackgroundMode = BackgroundMode.Transparent;
                tmplDataLabels.SeparatorType = DataLabelsSeparatorType.Comma;
                tmplDataLabels.IsAutoText = true;
                tmplDataLabels.NumberFormat = "0.00";

                // Apply the font settings to all data label objects
                tmplDataLabels.ApplyFont();

                // ------------------------------------------------------------
                // Step 3: (Optional) Save the template workbook for inspection
                // ------------------------------------------------------------
                string templatePath = "ChartTemplateWorkbook.xlsx";
                templateWb.Save(templatePath, SaveFormat.Xlsx);
                Console.WriteLine($"Template workbook saved to: {templatePath}");

                // ------------------------------------------------------------
                // Step 4: Create a new workbook where the template will be applied
                // ------------------------------------------------------------
                Workbook targetWb = new Workbook();
                Worksheet targetWs = targetWb.Worksheets[0];

                // Populate different data for the target chart
                targetWs.Cells["A1"].PutValue("Category");
                targetWs.Cells["A2"].PutValue("W");
                targetWs.Cells["A3"].PutValue("X");
                targetWs.Cells["A4"].PutValue("Y");
                targetWs.Cells["A5"].PutValue("Z");

                targetWs.Cells["B1"].PutValue("Value");
                targetWs.Cells["B2"].PutValue(15);
                targetWs.Cells["B3"].PutValue(25);
                targetWs.Cells["B4"].PutValue(35);
                targetWs.Cells["B5"].PutValue(45);

                // Add a fresh chart that will receive the template settings
                int targetChartIdx = targetWs.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart targetChart = targetWs.Charts[targetChartIdx];

                // Set the data range for the new chart (the data itself can differ)
                targetChart.NSeries.Add("B2:B5", true);
                targetChart.NSeries.CategoryData = "A2:A5";

                // ------------------------------------------------------------
                // Step 5: Apply the previously defined template settings to the new chart
                // ------------------------------------------------------------
                ApplyDataLabelTemplate(tmplSeries, targetChart.NSeries[0]);

                // ------------------------------------------------------------
                // Step 6: Save the resulting workbook
                // ------------------------------------------------------------
                string resultPath = "ChartWithAppliedTemplate.xlsx";
                targetWb.Save(resultPath, SaveFormat.Xlsx);
                Console.WriteLine($"Result workbook saved to: {resultPath}");

                Console.WriteLine("Chart template creation and application completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        private static void ApplyDataLabelTemplate(Series source, Series target)
        {
            if (source == null || target == null) return;

            DataLabels srcLabels = source.DataLabels;
            DataLabels tgtLabels = target.DataLabels;

            tgtLabels.ShowValue = srcLabels.ShowValue;
            tgtLabels.ShowCategoryName = srcLabels.ShowCategoryName;
            tgtLabels.Position = srcLabels.Position;
            tgtLabels.Font.Color = srcLabels.Font.Color;
            tgtLabels.Font.Size = srcLabels.Font.Size;
            tgtLabels.Font.IsBold = srcLabels.Font.IsBold;
            tgtLabels.BackgroundMode = srcLabels.BackgroundMode;
            tgtLabels.SeparatorType = srcLabels.SeparatorType;
            tgtLabels.IsAutoText = srcLabels.IsAutoText;
            tgtLabels.NumberFormat = srcLabels.NumberFormat;

            // Apply the font settings to all data label objects
            tgtLabels.ApplyFont();
        }
    }
}
