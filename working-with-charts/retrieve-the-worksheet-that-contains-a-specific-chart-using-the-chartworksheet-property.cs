// Title: How to obtain the worksheet that contains a specific chart using the Chart.Worksheet property in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# get worksheet from chart object | Chart.Worksheet property usage example in .NET | Find parent worksheet of a column chart with Aspose.Cells | Retrieve chart's owning worksheet using Aspose.Cells API | C# code to identify worksheet that holds a chart in Aspose.Cells
// Tags: access chart parent sheet Aspose.Cells | retrieve worksheet hosting a chart C# | Aspose.Cells chart ownership lookup | column chart sheet reference Aspose.Cells | identify worksheet of a chart Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook, adds sample data, inserts a column chart, and then uses the Chart.Worksheet property to retrieve the worksheet that contains the chart, prints its name, and saves the file as an XLSX document.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet and give it a meaningful name
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";

            // Populate sample data for the chart
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["A4"].PutValue("C");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(30);

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);          // Data values
            chart.NSeries.CategoryData = "A2:A4";      // Category labels

            // Retrieve the worksheet that contains this chart using Chart.Worksheet property
            Worksheet chartParentWorksheet = chart.Worksheet;

            // Output the name of the worksheet that holds the chart
            Console.WriteLine("The chart resides in worksheet: " + chartParentWorksheet.Name);

            // Save the workbook (optional, demonstrates that the file is valid)
            string outputPath = "ChartWorksheetDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine("Workbook saved to: " + outputPath);
        }
        catch (Exception ex)
        {
            // Report any errors that occur during execution
            Console.WriteLine("Error: " + ex.Message);
        }
    }
}
