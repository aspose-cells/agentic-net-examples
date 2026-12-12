// Title: Check for primary and secondary category axes in an Excel chart using Aspose.Cells chart.HasAxis (C#)
// Common Searches: how to use chart.HasAxis to determine if a category axis exists in Aspose.Cells C# | Aspose.Cells C# example checking primary category axis in a column chart | detect secondary category axis with Aspose.Cells chart.HasAxis method | C# code to verify presence of value axis in an Excel chart using Aspose.Cells | sample program to list chart axes availability in an Aspose.Cells workbook
// Tags: Aspose.Cells chart.HasAxis usage | C# detect chart category axis | Excel chart axis presence check Aspose.Cells | primary vs secondary axis detection Aspose.Cells | column chart axis verification C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartAxisCheckDemo
{
    // Creates a workbook, adds sample data and a column chart, then uses chart.HasAxis to determine whether primary and secondary category and value axes are present, prints the results, and saves the file as ChartAxisCheckDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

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
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart (including both categories and values)
            chart.SetChartDataRange("A1:B4", true);

            // Determine whether a primary category axis exists
            bool hasPrimaryCategoryAxis = chart.HasAxis(AxisType.Category, true);
            // Determine whether a secondary category axis exists (most charts don't have one)
            bool hasSecondaryCategoryAxis = chart.HasAxis(AxisType.Category, false);

            Console.WriteLine("Primary Category Axis present: " + hasPrimaryCategoryAxis);
            Console.WriteLine("Secondary Category Axis present: " + hasSecondaryCategoryAxis);

            // Optionally, also check value axes for completeness
            bool hasPrimaryValueAxis = chart.HasAxis(AxisType.Value, true);
            bool hasSecondaryValueAxis = chart.HasAxis(AxisType.Value, false);
            Console.WriteLine("Primary Value Axis present: " + hasPrimaryValueAxis);
            Console.WriteLine("Secondary Value Axis present: " + hasSecondaryValueAxis);

            // Save the workbook so you can inspect the chart manually if desired
            string outputPath = "ChartAxisCheckDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine("Workbook saved to " + outputPath);
        }
    }
}
