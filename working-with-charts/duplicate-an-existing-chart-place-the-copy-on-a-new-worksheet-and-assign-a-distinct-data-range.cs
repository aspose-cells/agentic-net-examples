using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartDuplicationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate the first worksheet with data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "SourceData";

                // Header
                sourceSheet.Cells["A1"].PutValue("Category");
                sourceSheet.Cells["B1"].PutValue("Value");

                // Sample data
                string[] categories = { "A", "B", "C", "D", "E" };
                double[] values = { 10, 20, 30, 25, 15 };

                for (int i = 0; i < categories.Length; i++)
                {
                    sourceSheet.Cells[i + 1, 0].PutValue(categories[i]); // Column A
                    sourceSheet.Cells[i + 1, 1].PutValue(values[i]);   // Column B
                }

                // -----------------------------------------------------------------
                // 2. Add a chart to the source worksheet based on the data above
                // -----------------------------------------------------------------
                int chartIndex = sourceSheet.Charts.Add(ChartType.Column, 5, 0, 20, 7);
                Chart originalChart = sourceSheet.Charts[chartIndex];
                originalChart.Title.Text = "Original Chart";

                // Add series – the formula points to the values in column B
                originalChart.NSeries.Add("SourceData!B2:B6", true);
                // Set category (X) axis labels
                originalChart.NSeries.CategoryData = "SourceData!A2:A6";

                // -----------------------------------------------------------------
                // 3. Create a new worksheet that will host the duplicated chart
                // -----------------------------------------------------------------
                Worksheet targetSheet = workbook.Worksheets.Add("DuplicatedChartSheet");

                // Populate the target sheet with a different data set
                targetSheet.Cells["A1"].PutValue("Category");
                targetSheet.Cells["C1"].PutValue("NewValue");

                string[] newCategories = { "V", "W", "X", "Y", "Z" };
                double[] newValues = { 12, 22, 18, 28, 24 };

                for (int i = 0; i < newCategories.Length; i++)
                {
                    targetSheet.Cells[i + 1, 0].PutValue(newCategories[i]); // Column A (categories)
                    targetSheet.Cells[i + 1, 2].PutValue(newValues[i]);    // Column C (new values)
                }

                // -----------------------------------------------------------------
                // 4. Duplicate the original chart onto the new worksheet
                // -----------------------------------------------------------------
                // Create a new chart on the target sheet with the same type as the original
                int dupChartIndex = targetSheet.Charts.Add(originalChart.Type, 5, 0, 20, 7);
                Chart duplicatedChart = targetSheet.Charts[dupChartIndex];
                duplicatedChart.Title.Text = "Duplicated Chart with New Data";

                // Copy series definitions from the original chart
                duplicatedChart.NSeries.Clear();
                foreach (Series srcSeries in originalChart.NSeries)
                {
                    // Preserve the same series formula; it will be re‑assigned later.
                    duplicatedChart.NSeries.Add(srcSeries.Values, true);
                }

                // Copy category (X‑axis) labels definition
                duplicatedChart.NSeries.CategoryData = originalChart.NSeries.CategoryData;

                // -----------------------------------------------------------------
                // 5. Re‑assign the data range of the duplicated chart to the new data
                // -----------------------------------------------------------------
                // Update the series values to point to column C of the target sheet
                duplicatedChart.NSeries[0].Values = "DuplicatedChartSheet!C2:C6";

                // Update the category (X‑axis) labels to use the new categories in column A
                duplicatedChart.NSeries.CategoryData = "DuplicatedChartSheet!A2:A6";

                // -----------------------------------------------------------------
                // 6. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "ChartDuplicationResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}