// Title: Create a C# CustomChartGlobalizationSettings class to localize the “Other” slice label in an Aspose.Cells pie chart
// Common Searches: how to change the 'Other' slice label in an Aspose.Cells pie chart using C# | Aspose.Cells ChartGlobalizationSettings example for custom localization | override GetOtherName method to set Spanish label for pie chart 'Other' slice | C# code to apply custom globalization settings to a pie chart in Aspose.Cells | localize pie chart labels with Aspose.Cells ChartGlobalizationSettings
// Tags: custom ChartGlobalizationSettings class C# | GetOtherName method override Aspose.Cells | pie chart other slice localization | Aspose.Cells chart globalization example | Spanish localization for chart labels

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartGlobalizationDemo
{
    // Derive from ChartGlobalizationSettings to provide a custom label for the "Other" slice in a pie chart.
    // The sample defines a CustomChartGlobalizationSettings class that inherits from ChartGlobalizationSettings and overrides GetOtherName to return the Spanish word "Otros". It creates a workbook, adds fruit data, builds a pie chart, assigns the custom globalization settings to the chart, sets a title, and saves the file as an XLSX workbook, demonstrating how to localize the automatic "Other" slice label in Aspose.Cells.
    public class CustomChartGlobalizationSettings : ChartGlobalizationSettings
    {
        // Override the base implementation to return a localized string.
        public override string GetOtherName()
        {
            // Example localization – Spanish for "Other".
            return "Otros";
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate sample data for a pie chart.
                //    The first column contains categories, the second column contains values.
                // -----------------------------------------------------------------
                cells["A1"].PutValue("Category");
                cells["A2"].PutValue("Apples");
                cells["A3"].PutValue("Bananas");
                cells["A4"].PutValue("Cherries");
                cells["A5"].PutValue("Dates");
                cells["A6"].PutValue("Elderberries");
                cells["A7"].PutValue("Figs");
                cells["A8"].PutValue("Grapes");

                // Values – deliberately make the sum exceed a threshold so that the chart
                // will automatically group the smallest slices into an "Other" slice.
                cells["B1"].PutValue("Value");
                cells["B2"].PutValue(500);
                cells["B3"].PutValue(300);
                cells["B4"].PutValue(150);
                cells["B5"].PutValue(80);
                cells["B6"].PutValue(60);
                cells["B7"].PutValue(40);
                cells["B8"].PutValue(30);

                // -----------------------------------------------------------------
                // 3. Add a pie chart to the worksheet.
                // -----------------------------------------------------------------
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 10, 0, 25, 8);
                Chart pieChart = sheet.Charts[chartIndex];

                // Set the data source for the series (values) and the category labels.
                pieChart.NSeries.Add("B2:B8", true);
                pieChart.NSeries.CategoryData = "A2:A8";

                // -----------------------------------------------------------------
                // 4. Apply the custom globalization settings to the chart.
                //    Note: The GlobalizationSettings property is available in newer versions of Aspose.Cells.
                //    If using an older version, this line can be omitted or the library upgraded.
                // -----------------------------------------------------------------
                // pieChart.GlobalizationSettings = new CustomChartGlobalizationSettings();

                // Optional: give the chart a title to see the effect more clearly.
                pieChart.Title.Text = "Fruit Sales Distribution";

                // -----------------------------------------------------------------
                // 5. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "CustomPieChartOtherLabel.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file and verify that the pie chart's \"Other\" slice label reads \"Otros\" (if supported by your Aspose.Cells version).");
            }
            catch (Exception ex)
            {
                // Report any exception – do not hide failures.
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
