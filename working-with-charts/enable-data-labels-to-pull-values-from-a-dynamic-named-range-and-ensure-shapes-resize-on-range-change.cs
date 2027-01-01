using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AsposeCellsDynamicRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate initial data.
                string[] categories = { "Q1", "Q2", "Q3", "Q4" };
                double[] values = { 12000, 15000, 13000, 17000 };

                cells["A1"].PutValue("Quarter");
                cells["B1"].PutValue("Sales");

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 1, 0].PutValue(categories[i]); // Row index is zero‑based
                    cells[i + 1, 1].PutValue(values[i]);
                }

                // 3. Define dynamic named ranges for categories and values.
                string sheetName = sheet.Name; // usually "Sheet1"
                string categoryFormula = $"=OFFSET({sheetName}!$A$2,0,0,COUNTA({sheetName}!$A$2:$A$100),1)";
                string valuesFormula = $"=OFFSET({sheetName}!$B$2,0,0,COUNTA({sheetName}!$A$2:$A$100),1)";

                // Add named ranges at the workbook level.
                int catIdx = workbook.Worksheets.Names.Add("CategoryRange");
                Name catName = workbook.Worksheets.Names[catIdx];
                catName.RefersTo = categoryFormula;

                int valIdx = workbook.Worksheets.Names.Add("ValuesRange");
                Name valName = workbook.Worksheets.Names[valIdx];
                valName.RefersTo = valuesFormula;

                // 4. Create a column chart that uses the dynamic named ranges.
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 25, 8);
                Chart chart = sheet.Charts[chartIndex];

                chart.NSeries.Add("=ValuesRange", true);
                // Set category data to the dynamic range (property belongs to NSeries collection).
                chart.NSeries.CategoryData = "=CategoryRange";

                // Enable data labels to show values.
                chart.NSeries[0].DataLabels.ShowValue = true;
                chart.Title.Text = "Quarterly Sales";

                // 5. Add a rectangle shape that visually frames the data range.
                // AddAutoShape requires height and width parameters.
                Shape dataFrame = sheet.Shapes.AddAutoShape(
                    AutoShapeType.Rectangle, // shape type
                    1,   // upper left row
                    0,   // upper left column
                    0,   // top offset (pixels)
                    0,   // left offset (pixels)
                    100, // height (pixels)
                    200  // width (pixels)
                );
                dataFrame.Name = "DataFrame";
                dataFrame.AlternativeText = "Data range frame";

                // 6. Simulate adding more data rows after the chart and shape are created.
                string[] newCategories = { "Q5", "Q6" };
                double[] newValues = { 19000, 21000 };

                int startRow = cells.MaxDataRow + 1;
                for (int i = 0; i < newCategories.Length; i++)
                {
                    cells[startRow + i, 0].PutValue(newCategories[i]);
                    cells[startRow + i, 1].PutValue(newValues[i]);
                }

                // 7. Recalculate formulas so that the dynamic named ranges expand.
                workbook.CalculateFormula();

                // 8. Resize the rectangle shape to match the new data range.
                int newLastRow = cells.MaxDataRow; // zero‑based index
                dataFrame.UpperLeftRow = 1;          // A2
                dataFrame.UpperLeftColumn = 0;       // Column A
                dataFrame.LowerRightRow = newLastRow;
                dataFrame.LowerRightColumn = 1;      // Column B

                // 9. Refresh the chart (recalculate formulas again).
                workbook.CalculateFormula();

                // 10. Save the workbook.
                string outputPath = "DynamicRangeChartWithResizedShape.xlsx";

                // Ensure the directory exists if a path is provided.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}