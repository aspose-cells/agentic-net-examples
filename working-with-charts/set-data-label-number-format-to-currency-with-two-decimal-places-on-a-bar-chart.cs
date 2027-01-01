// Title: Format bar chart data labels as currency with two decimal places using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set currency format for bar chart data labels | How to display two decimal places on Excel chart data labels with Aspose.Cells | Apply custom number format to series data labels in a bar chart using Aspose.Cells | C# example for formatting chart data labels as $#,##0.00 in Aspose.Cells | Saving an Excel workbook with a bar chart that shows currency values in data labels
// Tags: Aspose.Cells bar chart data label number format | C# set currency pattern for chart series labels | Excel chart data label formatting with Aspose.Cells | custom number format for Aspose.Cells chart data labels | save workbook with formatted chart labels Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook, adds sample data, inserts a bar chart, enables data labels, applies a currency number format with two decimal places to the labels, and saves the file as BarChartCurrencyLabels.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Populate sample data for the chart
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["B2"].PutValue(1234.56);
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["B3"].PutValue(789.01);
            sheet.Cells["A4"].PutValue("C");
            sheet.Cells["B4"].PutValue(456.78);

            // Add a bar chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Bar, 5, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];
            chart.Title.Text = "Bar Chart with Currency Data Labels";

            // Set the data source for the chart
            chart.NSeries.Add("B2:B4", true);          // Values
            chart.NSeries.CategoryData = "A2:A4";      // Categories

            // Access the first series (there is only one)
            Series series = chart.NSeries[0];

            // Ensure data labels are displayed
            series.DataLabels.ShowValue = true;

            // Set the number format of the data labels to currency with two decimal places
            series.DataLabels.NumberFormat = "$#,##0.00";

            // Save the workbook to a file
            string outputPath = "BarChartCurrencyLabels.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
