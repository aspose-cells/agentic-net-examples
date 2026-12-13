// Title: Get the parent worksheet of a chart using Chart.Worksheet and print its name with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# retrieve worksheet name from a chart object | how to access the worksheet that contains a chart in Aspose.Cells | using Chart.Worksheet property to identify chart's parent sheet in .NET | log chart's parent worksheet name for debugging Aspose.Cells | C# Aspose.Cells get chart's parent worksheet reference
// Tags: Chart.Worksheet Aspose.Cells API | get chart parent worksheet C# | output chart worksheet name .NET | debugging chart location Aspose.Cells | access chart container sheet Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// Creates a workbook, adds sample data and a column chart, accesses the chart's parent worksheet via the Chart.Worksheet property, prints the worksheet name to the console, and saves the file as an .xlsx document.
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
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Retrieve the parent worksheet via Chart.Worksheet
            Worksheet parentWorksheet = chart.Worksheet;
            Console.WriteLine("Chart's parent worksheet name: " + parentWorksheet.Name);

            // Save the workbook to verify the chart was created
            string outputPath = "ChartParentWorksheetDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine("Workbook saved to: " + outputPath);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred: " + ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
