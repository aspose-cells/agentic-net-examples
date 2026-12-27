using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace LocalizedChartVerification
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the workbook
            const string outputPath = "LocalizedChart.xlsx";

            // Localized strings (French example)
            const string chartTitleLocalized = "Titre du graphique";
            const string valueAxisTitleLocalized = "Axe des valeurs";
            const string categoryAxisTitleLocalized = "Axe des catégories";

            try
            {
                // -------------------------------------------------
                // 1. Create a new workbook and populate source cells
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Localized strings placed in cells
                cells["A1"].PutValue(chartTitleLocalized);
                cells["B1"].PutValue(valueAxisTitleLocalized);
                cells["C1"].PutValue(categoryAxisTitleLocalized);

                // Sample data for the chart
                cells["D2"].PutValue("Catégorie 1");
                cells["D3"].PutValue("Catégorie 2");
                cells["D4"].PutValue("Catégorie 3");
                cells["E2"].PutValue(10);
                cells["E3"].PutValue(20);
                cells["E4"].PutValue(30);

                // -------------------------------------------------
                // 2. Add a chart and bind titles to the localized cells
                // -------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set data range
                chart.NSeries.Add("E2:E4", true);
                chart.NSeries.CategoryData = "D2:D4";

                // Bind titles directly from cell values
                chart.Title.Text = cells["A1"].StringValue;
                chart.ValueAxis.Title.Text = cells["B1"].StringValue;
                chart.CategoryAxis.Title.Text = cells["C1"].StringValue;

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during workbook creation: {ex.Message}");
                return;
            }

            // -------------------------------------------------
            // 3. Reload the workbook and verify the titles
            // -------------------------------------------------
            try
            {
                Workbook loadedWorkbook = new Workbook(outputPath);
                Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
                Chart loadedChart = loadedSheet.Charts[0];

                string loadedChartTitle = loadedChart.Title.Text;
                string loadedValueAxisTitle = loadedChart.ValueAxis.Title.Text;
                string loadedCategoryAxisTitle = loadedChart.CategoryAxis.Title.Text;

                bool titleMatch = loadedChartTitle == chartTitleLocalized;
                bool valueAxisMatch = loadedValueAxisTitle == valueAxisTitleLocalized;
                bool categoryAxisMatch = loadedCategoryAxisTitle == categoryAxisTitleLocalized;

                Console.WriteLine("Verification Results:");
                Console.WriteLine($"Chart Title      : Expected='{chartTitleLocalized}'   Actual='{loadedChartTitle}'   {(titleMatch ? "OK" : "MISMATCH")}");
                Console.WriteLine($"Value Axis Title : Expected='{valueAxisTitleLocalized}'   Actual='{loadedValueAxisTitle}'   {(valueAxisMatch ? "OK" : "MISMATCH")}");
                Console.WriteLine($"Category Axis Title : Expected='{categoryAxisTitleLocalized}'   Actual='{loadedCategoryAxisTitle}'   {(categoryAxisMatch ? "OK" : "MISMATCH")}");

                if (titleMatch && valueAxisMatch && categoryAxisMatch)
                {
                    Console.WriteLine("All localized titles are displayed correctly in the chart.");
                }
                else
                {
                    Console.WriteLine("One or more titles did not match the expected localized strings.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during verification: {ex.Message}");
            }
        }
    }
}