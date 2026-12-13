// Title: Set a chart’s category axis to a Date (TimeScale) axis with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# change chart category axis to time scale for date values | Create line chart with dates on X‑axis using Aspose.Cells .NET | How to use CategoryType.TimeScale in Aspose.Cells chart | Set base unit scale to days for date axis in Aspose.Cells C# | Convert chart category axis to DateAxis in Aspose.Cells workbook
// Tags: Aspose.Cells chart category axis TimeScale | C# date axis for line chart Aspose.Cells | set base unit scale days Aspose.Cells | populate worksheet with dates for chart Aspose.Cells | save workbook as Xlsx Aspose.Cells chart example

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChangeCategoryAxisToDateAxis
{
    // The sample creates a workbook, fills column A with sequential dates and column B with numeric values, adds a line chart, assigns the date range as the category data, changes the chart's CategoryAxis to a TimeScale (date) axis, sets the base unit scale to days for proper tick spacing, and saves the result as DateAxisChart.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample time‑based data
                // Column A – dates, Column B – numeric values
                sheet.Cells["A1"].PutValue("Date");
                sheet.Cells["B1"].PutValue("Value");

                DateTime startDate = new DateTime(2023, 1, 1);
                for (int i = 0; i < 10; i++)
                {
                    // Dates: 2023‑01‑01, 2023‑01‑02, ...
                    sheet.Cells[i + 1, 0].PutValue(startDate.AddDays(i));
                    // Some arbitrary values
                    sheet.Cells[i + 1, 1].PutValue((i + 1) * 10);
                }

                // Add a line chart that will use the date column as the category axis
                int chartIndex = sheet.Charts.Add(ChartType.Line, 5, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the series (values column)
                chart.NSeries.Add("B2:B11", true);
                // Set the category (X) data source – the dates column
                chart.NSeries.CategoryData = "A2:A11";

                // ------------------------------------------------------------
                // Change the category axis type to TimeScale (date axis)
                // ------------------------------------------------------------
                Axis categoryAxis = chart.CategoryAxis;
                categoryAxis.CategoryType = CategoryType.TimeScale; // Use TimeScale for date axis

                // Optional: define the base unit scale (e.g., days) for better tick spacing
                categoryAxis.BaseUnitScale = TimeUnit.Days;

                // Save the workbook
                string outFile = "DateAxisChart.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
