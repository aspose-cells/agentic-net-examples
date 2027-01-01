using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AddCheckBoxToChartSheet
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Add a worksheet that will contain the chart (acts as a chart sheet)
                Worksheet chartSheet = workbook.Worksheets.Add("MyChartSheet");

                // Add a column chart to the worksheet.
                // ChartCollection.Add requires position parameters (topRow, leftColumn, bottomRow, rightColumn).
                int chartIndex = chartSheet.Charts.Add(ChartType.Column, 5, 0, 20, 5);
                Chart chart = chartSheet.Charts[chartIndex];

                // Populate some data for the chart on the first worksheet (default sheet)
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("Value");
                dataSheet.Cells["A2"].PutValue("A");
                dataSheet.Cells["B2"].PutValue(10);
                dataSheet.Cells["A3"].PutValue("B");
                dataSheet.Cells["B3"].PutValue(20);
                dataSheet.Cells["A4"].PutValue("C");
                dataSheet.Cells["B4"].PutValue(30);

                // Set the chart's data source (use full sheet references)
                chart.NSeries.Add("=Sheet1!$B$2:$B$4", true);
                chart.NSeries.CategoryData = "=Sheet1!$A$2:$A$4";

                // Define checkbox position and size (row/column are zero‑based)
                int upperLeftRow = 2;
                int upperLeftColumn = 2;
                int height = 20; // pixels
                int width = 100; // pixels

                // Add the checkbox to the chart sheet
                int checkBoxIndex = chartSheet.CheckBoxes.Add(upperLeftRow, upperLeftColumn, height, width);
                CheckBox checkBox = chartSheet.CheckBoxes[checkBoxIndex];

                // Set checkbox properties
                checkBox.Value = false;          // Unchecked by default
                checkBox.Text = "Select";        // Label
                checkBox.Shadow = false;         // No shadow

                // Save the workbook
                string outputPath = "ChartSheetWithCheckBox.xlsx";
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