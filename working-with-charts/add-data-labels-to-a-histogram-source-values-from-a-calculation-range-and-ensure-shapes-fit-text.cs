using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsHistogramDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate raw data (Category and Base Value) and a calculated
                //    column that will be used as the source for data labels.
                // -----------------------------------------------------------------
                // Header
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Base Value");
                cells["C1"].PutValue("Calculated Value");

                // Sample data
                string[] categories = { "A", "B", "C", "D", "E" };
                double[] baseValues = { 12, 25, 18, 30, 22 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    cells[$"A{row}"].PutValue(categories[i]);
                    cells[$"B{row}"].PutValue(baseValues[i]);

                    // Example calculation: Base Value * 1.1 (10% increase)
                    // The result will be used for the data label.
                    cells[$"C{row}"].Formula = $"=B{row}*1.1";
                }

                // Recalculate the workbook so that the formula results are materialised.
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 3. Add a histogram (clustered column) chart.
                // -----------------------------------------------------------------
                // Parameters: chart type, upper-left row, upper-left column,
                // lower-right row, lower-right column.
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart.
                // Use the calculated values (column C) as the series values.
                // Categories are taken from column A.
                chart.NSeries.Add("C2:C6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // -----------------------------------------------------------------
                // 4. Configure data labels to show the calculated values.
                // -----------------------------------------------------------------
                Series series = chart.NSeries[0];
                series.DataLabels.ShowValue = true; // Show the value of the series point.
                // Use the correct enum for label position.
                series.DataLabels.Position = LabelPositionType.OutsideEnd;

                // -----------------------------------------------------------------
                // 5. Set chart title.
                // -----------------------------------------------------------------
                chart.Title.Text = "Histogram with Calculated Data Labels";

                // -----------------------------------------------------------------
                // 6. Save the workbook.
                // -----------------------------------------------------------------
                string outFile = "HistogramWithDataLabels.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                // Any exception is written to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}