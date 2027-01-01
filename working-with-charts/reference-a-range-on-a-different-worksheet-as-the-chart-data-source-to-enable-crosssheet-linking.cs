using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // -----------------------------------------------------------------
        // Worksheet that will contain the chart
        // -----------------------------------------------------------------
        Worksheet chartSheet = workbook.Worksheets[0];
        chartSheet.Name = "ChartSheet";

        // -----------------------------------------------------------------
        // Worksheet that will hold the source data (different sheet)
        // -----------------------------------------------------------------
        int dataSheetIdx = workbook.Worksheets.Add();
        Worksheet dataSheet = workbook.Worksheets[dataSheetIdx];
        dataSheet.Name = "DataSheet";

        // Populate source data on DataSheet
        dataSheet.Cells["A1"].PutValue("Month");
        dataSheet.Cells["B1"].PutValue("Sales");

        string[] months = { "Jan", "Feb", "Mar", "Apr", "May" };
        for (int i = 0; i < months.Length; i++)
        {
            // Column A – month names
            dataSheet.Cells[i + 2, 0].PutValue(months[i]);

            // Column B – sales figures
            dataSheet.Cells[i + 2, 1].PutValue((i + 1) * 10);
        }

        // -----------------------------------------------------------------
        // Add a chart on ChartSheet and link it to the range on DataSheet
        // -----------------------------------------------------------------
        // Parameters: chart type, top row, left column, bottom row, right column
        int chartIdx = chartSheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
        Chart chart = chartSheet.Charts[chartIdx];
        chart.Title.Text = "Monthly Sales (Cross‑Sheet)";

        // Define the data range and category range on the other worksheet.
        // Use single quotes around the sheet name in case it contains spaces.
        string valuesRange = "'DataSheet'!$B$2:$B$6";
        string categoryRange = "'DataSheet'!$A$2:$A$6";

        // Add the series (vertical = true means values are taken column‑wise)
        chart.NSeries.Add(valuesRange, true);
        chart.NSeries.CategoryData = categoryRange;

        // Optionally set the series name from a cell on the source sheet
        chart.NSeries[0].Name = "'DataSheet'!$B$1";

        // -----------------------------------------------------------------
        // Save the workbook
        // -----------------------------------------------------------------
        workbook.Save("CrossSheetChart.xlsx", SaveFormat.Xlsx);
        Console.WriteLine("Workbook saved as CrossSheetChart.xlsx");
    }
}