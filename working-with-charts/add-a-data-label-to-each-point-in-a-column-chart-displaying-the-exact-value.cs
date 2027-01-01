using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // Populate sample data for the column chart
        // Category labels in column A
        sheet.Cells["A1"].PutValue("Category");
        sheet.Cells["A2"].PutValue("Jan");
        sheet.Cells["A3"].PutValue("Feb");
        sheet.Cells["A4"].PutValue("Mar");
        sheet.Cells["A5"].PutValue("Apr");

        // Values in column B
        sheet.Cells["B1"].PutValue("Sales");
        sheet.Cells["B2"].PutValue(1200);
        sheet.Cells["B3"].PutValue(850);
        sheet.Cells["B4"].PutValue(970);
        sheet.Cells["B5"].PutValue(1430);

        // Add a column chart to the worksheet
        int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
        Chart chart = sheet.Charts[chartIndex];

        // Set the data source for the series (values only)
        chart.NSeries.Add("B2:B5", true);
        // Set the category (X) axis labels
        chart.NSeries.CategoryData = "A2:A5";

        // Ensure the series itself shows data labels (fallback for all points)
        chart.NSeries[0].DataLabels.ShowValue = true;

        // Iterate through each point in the series and configure its data label
        for (int i = 0; i < chart.NSeries[0].Points.Count; i++)
        {
            ChartPoint point = chart.NSeries[0].Points[i];

            // Show the exact value for this point
            point.DataLabels.ShowValue = true;

            // Optional: format the label to display as a number with no decimal places
            point.DataLabels.NumberFormat = "0";

            // Optional: position the label outside the end of the column
            point.DataLabels.Position = LabelPositionType.OutsideEnd;

            // Optional: set a custom font color for better visibility
            point.DataLabels.Font.Color = Color.DarkBlue;
        }

        // Save the workbook to a file
        string outputPath = "ColumnChartWithDataLabels.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);

        Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
    }
}