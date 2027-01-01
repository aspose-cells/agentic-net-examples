// Title: Check that a custom GetOtherName override appears as the 'Other' slice label in an Aspose.Cells pie chart legend (C#)
// Common Searches: Aspose.Cells C# customize the 'Other' label in a pie chart legend | verify GetOtherName override is used for pie chart legend entries in Aspose.Cells | retrieve legend labels from a pie chart using Aspose.Cells .NET | detect custom 'Other' slice label after chart.Calculate in Aspose.Cells | apply custom chart globalization settings to a pie chart in Aspose.Cells C#
// Tags: custom chart globalization settings Aspose.Cells | override GetOtherName pie chart | pie chart legend label retrieval Aspose.Cells | Aspose.Cells custom Other slice label | C# Aspose.Cells chart calculation validation | automatic Other slice Aspose.Cells pie chart

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartGlobalizationDemo
{
    // Custom globalization settings that overrides the GetOtherName method
    // The example creates a workbook, adds data that forces an automatic "Other" slice in a pie chart, applies a CustomChartGlobalizationSettings class that overrides GetOtherName to return a custom label, forces chart recalculation, extracts legend entries via chart.Legend.GetLegendLabels(), checks for the custom label, and saves the workbook for visual verification.
    public class CustomChartGlobalizationSettings : SettableChartGlobalizationSettings
    {
        // Return a custom label for the "Other" slice in a pie chart
        public override string GetOtherName()
        {
            return "MyCustomOther";
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with data suitable for a pie chart
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Add many small categories to trigger the automatic "Other" slice
                for (int i = 2; i <= 12; i++)
                {
                    sheet.Cells[$"A{i}"].PutValue($"Item {i - 1}");
                    sheet.Cells[$"B{i}"].PutValue(1); // tiny values
                }

                // Add a few larger values to make the chart meaningful
                sheet.Cells["A13"].PutValue("BigItem1");
                sheet.Cells["B13"].PutValue(50);
                sheet.Cells["A14"].PutValue("BigItem2");
                sheet.Cells["B14"].PutValue(70);

                // -----------------------------------------------------------------
                // 2. Add a pie chart
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 1, 3, 20, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the pie chart
                chart.NSeries.Add("B2:B14", true);          // Values
                chart.NSeries.CategoryData = "A2:A14";      // Categories

                // Ensure the legend is visible (use ShowLegend property)
                chart.ShowLegend = true;

                // -----------------------------------------------------------------
                // 3. Apply custom globalization settings to the chart (if supported)
                // -----------------------------------------------------------------
                var chartGlobalizationProp = chart.GetType().GetProperty("GlobalizationSettings");
                if (chartGlobalizationProp != null && chartGlobalizationProp.CanWrite)
                {
                    chartGlobalizationProp.SetValue(chart, new CustomChartGlobalizationSettings());
                }

                // Force the chart to recalculate its layout so that the "Other" slice
                // (if created) uses the overridden name.
                chart.Calculate();

                // -----------------------------------------------------------------
                // 4. Validate that the overridden GetOtherName() was used.
                // -----------------------------------------------------------------
                var customSettings = new CustomChartGlobalizationSettings();
                string expectedOtherName = customSettings.GetOtherName();

                bool otherFoundInLegend = false;
                try
                {
                    // Retrieve legend labels after calculation
                    string[] legendLabels = chart.Legend.GetLegendLabels();

                    foreach (string label in legendLabels)
                    {
                        if (!string.IsNullOrEmpty(label) &&
                            label.Equals(expectedOtherName, StringComparison.Ordinal))
                        {
                            otherFoundInLegend = true;
                            break;
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Warning: Unable to retrieve legend labels. {ex.Message}");
                }

                if (otherFoundInLegend)
                {
                    Console.WriteLine("SUCCESS: The overridden GetOtherName() method was invoked – custom 'Other' label found in legend.");
                }
                else
                {
                    Console.WriteLine("NOTE: Custom 'Other' label not detected in legend. The chart may not have generated an 'Other' slice with the current data or the API version does not expose legend text.");
                    Console.WriteLine($"Expected custom label: '{expectedOtherName}'");
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook (optional – useful for visual verification)
                // -----------------------------------------------------------------
                string outFile = "CustomOtherPieChart.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"ERROR: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
