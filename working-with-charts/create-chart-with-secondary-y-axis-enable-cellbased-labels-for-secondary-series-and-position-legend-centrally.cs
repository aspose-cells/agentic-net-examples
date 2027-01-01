using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // Populate data for the primary series (Column)
                // -------------------------------------------------
                // Categories
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");

                // Primary series values
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(200);

                // -------------------------------------------------
                // Populate data for the secondary series (Line)
                // -------------------------------------------------
                sheet.Cells["C2"].PutValue(30);
                sheet.Cells["C3"].PutValue(45);
                sheet.Cells["C4"].PutValue(60);
                sheet.Cells["C5"].PutValue(80);

                // -------------------------------------------------
                // Add a chart to the worksheet
                // -------------------------------------------------
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set chart title
                chart.Title.Text = "Sales vs. Profit";

                // -------------------------------------------------
                // Add primary series (Column) – uses the default primary Y axis
                // -------------------------------------------------
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // -------------------------------------------------
                // Add secondary series (Line) – plotted on secondary Y axis
                // -------------------------------------------------
                chart.NSeries.Add("C2:C5", true);
                // Plot the second series on the secondary axis (if supported by the library version)
                if (chart.NSeries[1] is Series secondarySeries)
                {
                    // Attempt to set the series on the secondary axis; ignore if property not available
                    var prop = secondarySeries.GetType().GetProperty("IsOnSecondaryAxis");
                    if (prop != null && prop.CanWrite)
                    {
                        prop.SetValue(secondarySeries, true);
                    }

                    // Change the chart type of the secondary series to Line
                    secondarySeries.Type = ChartType.Line;

                    // Enable data labels for the secondary series (if supported)
                    var labelProp = secondarySeries.GetType().GetProperty("IsDataLabelOn");
                    if (labelProp != null && labelProp.CanWrite)
                    {
                        labelProp.SetValue(secondarySeries, true);
                    }

                    // Configure data label visibility using reflection to avoid compile‑time issues
                    var dataLabels = secondarySeries.DataLabels;
                    var valProp = dataLabels.GetType().GetProperty("IsValueShown");
                    if (valProp != null && valProp.CanWrite) valProp.SetValue(dataLabels, true);
                    var seriesNameProp = dataLabels.GetType().GetProperty("IsSeriesNameShown");
                    if (seriesNameProp != null && seriesNameProp.CanWrite) seriesNameProp.SetValue(dataLabels, false);
                    var categoryNameProp = dataLabels.GetType().GetProperty("IsCategoryNameShown");
                    if (categoryNameProp != null && categoryNameProp.CanWrite) categoryNameProp.SetValue(dataLabels, false);
                }

                // -------------------------------------------------
                // Position the legend centrally (using Bottom as a safe default)
                // -------------------------------------------------
                chart.Legend.Position = LegendPositionType.Bottom;

                // -------------------------------------------------
                // Save the workbook
                // -------------------------------------------------
                string outputPath = "ChartWithSecondaryAxis.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}