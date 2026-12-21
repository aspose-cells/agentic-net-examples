// Title: Convert the X axis from category to date axis in an Aspose.Cells line chart using C#
// Common Searches: Aspose.Cells C# change chart X axis to date axis | set BaseUnitScale to Days for line chart in Aspose.Cells | format date axis labels with TickLabels.NumberFormat in Aspose.Cells C# | how to assign CategoryAxis.TickLabels number format for date axis | create line chart with chronological dates in Aspose.Cells C# example
// Tags: Aspose.Cells line chart date axis | C# set chart CategoryAxis BaseUnitScale | TickLabels number format for date axis Aspose.Cells | populate worksheet with dates for chart Aspose.Cells | NSeries category data dates Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook, fills column A with sequential dates and column B with numeric values, adds a line chart, links the series to the data, then switches the X (category) axis to a date axis by setting BaseUnitScale to Days and applying a "yyyy-mm-dd" format to TickLabels before saving the file as DateAxisChart.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // -----------------------------------------------------------------
            // 2. Populate sample data: Column A – dates, Column B – numeric values.
            // -----------------------------------------------------------------
            worksheet.Cells["A1"].PutValue("Date");
            worksheet.Cells["B1"].PutValue("Value");

            DateTime startDate = new DateTime(2023, 1, 1);
            for (int i = 0; i < 10; i++)
            {
                // Date values (chronological)
                worksheet.Cells[i + 1, 0].PutValue(startDate.AddDays(i));
                // Corresponding numeric values
                worksheet.Cells[i + 1, 1].PutValue(i * 10 + 5);
            }

            // -----------------------------------------------------------------
            // 3. Add a line chart to the worksheet.
            // -----------------------------------------------------------------
            // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
            int chartIndex = worksheet.Charts.Add(ChartType.Line, 5, 0, 20, 15);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data range for the series (values) and the category data (dates)
            chart.NSeries.Add("B2:B11", true);          // Values
            chart.NSeries.CategoryData = "A2:A11";      // Dates

            // -----------------------------------------------------------------
            // 4. Switch the X (category) axis to a date axis.
            // -----------------------------------------------------------------
            Axis categoryAxis = chart.CategoryAxis;

            // Define the base unit (days) for better tick spacing.
            categoryAxis.BaseUnitScale = TimeUnit.Days;

            // Optional: set a number format for the axis labels.
            // In newer versions the NumberFormat property is not available directly on Axis.
            // Use TickLabels.NumberFormat instead.
            if (categoryAxis.TickLabels != null)
            {
                categoryAxis.TickLabels.NumberFormat = "yyyy-mm-dd";
            }

            // -----------------------------------------------------------------
            // 5. Save the workbook.
            // -----------------------------------------------------------------
            string outputPath = "DateAxisChart.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Chart created successfully. Saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
