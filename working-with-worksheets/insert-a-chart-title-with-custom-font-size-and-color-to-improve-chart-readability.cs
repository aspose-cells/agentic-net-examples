using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data for the chart
            cells["A1"].PutValue("Month");
            cells["B1"].PutValue("Revenue");
            cells["A2"].PutValue("Jan");
            cells["A3"].PutValue("Feb");
            cells["A4"].PutValue("Mar");
            cells["B2"].PutValue(12000);
            cells["B3"].PutValue(15000);
            cells["B4"].PutValue(18000);

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data source for the chart
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Insert a chart title with custom font size and color
            chart.Title.Text = "Quarterly Revenue";
            chart.Title.IsVisible = true;                     // Ensure the title is displayed
            chart.Title.Font.Size = 16;                       // Font size in points
            chart.Title.Font.Color = Color.DarkBlue;          // Custom title color
            chart.Title.TextHorizontalAlignment = TextAlignmentType.Center; // Center align

            // Save the workbook to a file
            string outputFile = "ChartWithCustomTitle.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}