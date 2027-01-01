using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsDataLabelAlignment
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the horizontal bar chart
                //    Column A – Categories, Column B – Values
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Alpha");
                sheet.Cells["B2"].PutValue(40);
                sheet.Cells["A3"].PutValue("Beta");
                sheet.Cells["B3"].PutValue(70);
                sheet.Cells["A4"].PutValue("Gamma");
                sheet.Cells["B4"].PutValue(55);

                // 3. Add a horizontal bar chart (Bar chart type is horizontal by default)
                //    Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Bar, 6, 0, 20, 7);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data source for the chart
                //    Series values are in B2:B4, categories are in A2:A4
                chart.NSeries.Add("B2:B4", true);
                // CategoryData property is optional for this simple example; Aspose.Cells will infer categories from the first column.
                // chart.NSeries[0].CategoryData = "A2:A4";

                // 5. Enable data labels for the series
                chart.NSeries[0].DataLabels.ShowValue = true;

                // 6. Right‑justify the data label text.
                //    For a horizontal bar chart the OutsideEnd position aligns the label to the right side of each bar.
                chart.NSeries[0].DataLabels.Position = LabelPositionType.OutsideEnd;

                // Optional: make the labels a little larger for visibility
                chart.NSeries[0].DataLabels.Font.Size = 10;

                // 7. Save the workbook to a file
                string outputPath = "HorizontalBarChart_RightJustifiedDataLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Data labels are right‑justified on the horizontal bar chart.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}