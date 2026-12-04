// Title: How to localize only chart titles, axis titles, and legend text in Aspose.Cells for .NET while preserving worksheet data
// Common Searches: Aspose.Cells C# localize chart title and axis labels without changing worksheet data | SettableChartGlobalizationSettings example for translating chart legend in .NET | Change chart language in an Excel file using Aspose.Cells while keeping numeric values intact | C# code to apply Spanish labels to Excel chart elements with Aspose.Cells | How to keep data values unchanged when localizing Excel chart text with Aspose.Cells
// Tags: Aspose.Cells chart title translation C# | SettableChartGlobalizationSettings axis title localization | Excel chart legend text localization Aspose.Cells | preserve numeric data during chart localization .NET | localize chart elements without modifying cell values

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartLocalizationDemo
{
    // The example creates a workbook, fills cells with month and sales data, adds a column chart, and uses SettableChartGlobalizationSettings to assign Spanish strings to the chart title, axis titles, and the series name shown in the legend. Only the chart's textual elements are localized; the underlying numeric data remains unchanged. The workbook is saved as LocalizedChart.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate sample data (these values will NOT be localized)
            cells["A1"].PutValue("Month");
            cells["B1"].PutValue("Sales");
            cells["A2"].PutValue("Jan");
            cells["A3"].PutValue("Feb");
            cells["A4"].PutValue("Mar");
            cells["B2"].PutValue(1200);
            cells["B3"].PutValue(1500);
            cells["B4"].PutValue(1800);

            // Add a column chart that uses the data above
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
            Chart chart = worksheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);          // Values
            chart.NSeries.CategoryData = "A2:A4";      // Categories

            // -----------------------------------------------------------------
            // Localization: only affect chart title, axis titles, and legend
            // -----------------------------------------------------------------
            // Create a SettableChartGlobalizationSettings instance and define
            // the localized strings you want to appear on the chart.
            SettableChartGlobalizationSettings localization = new SettableChartGlobalizationSettings();

            // Example: Spanish localization
            localization.SetChartTitleName("Ventas Mensuales");      // Chart title
            localization.SetAxisTitleName("Valor de Ventas");       // Axis titles
            localization.SetLegendIncreaseName("Incremento");       // Legend entry (series name)
            localization.SetLegendDecreaseName("Decremento");       // Not used in this demo
            localization.SetLegendTotalName("Total");               // Not used in this demo
            localization.SetOtherName("Otro");                      // Not used in this demo

            // Apply the localized strings to the chart elements
            chart.Title.Text = localization.GetChartTitleName();

            // Axis titles (both value and category axes)
            chart.ValueAxis.Title.Text = localization.GetAxisTitleName();
            chart.CategoryAxis.Title.Text = localization.GetAxisTitleName();

            // Legend: the legend displays the series name. Set it to a localized value.
            if (chart.NSeries.Count > 0)
            {
                chart.NSeries[0].Name = localization.GetLegendIncreaseName();
            }

            // -----------------------------------------------------------------
            // Save the workbook – data values remain unchanged, only the
            // chart's textual elements are localized.
            // -----------------------------------------------------------------
            string outputPath = "LocalizedChart.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}
