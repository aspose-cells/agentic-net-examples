// Title: Setting the X‑axis as a Date axis for a line chart with Aspose.Cells in C# (.NET)
// Common Searches: Aspose.Cells C# line chart with dates on the X axis | How to configure the category axis as a date type in Aspose.Cells .NET | Create a time‑series line chart in Excel using Aspose.Cells for .NET | Display dates on the X‑axis of an Aspose.Cells chart in C# | Aspose.Cells example for date axis formatting in a line chart
// Tags: Aspose.Cells line chart date axis | C# set chart category axis to date | Aspose.Cells time series chart example | Excel X axis date formatting Aspose.Cells | Aspose.Cells chart axis type Date .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook, writes sequential dates in column A and numeric values in column B, adds a line chart, assigns A1:A10 as the category (X‑axis) range, which Aspose.Cells automatically treats as a Date axis, and saves the file as DateAxisChart.xlsx.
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

            // Populate sample time‑based data (dates in column A, values in column B)
            DateTime startDate = new DateTime(2023, 1, 1);
            for (int i = 0; i < 10; i++)
            {
                cells[i, 0].PutValue(startDate.AddDays(i));   // Date
                cells[i, 1].PutValue(10 + i * 5);            // Numeric value
            }

            // Add a line chart (position and size are set in the Add method)
            int chartIndex = sheet.Charts.Add(ChartType.Line, 0, 0, 350, 300);
            Chart chart = sheet.Charts[chartIndex];

            // Define the data range for the chart
            chart.NSeries.Add("A1:B10", true);
            chart.NSeries.CategoryData = "A1:A10";

            // The X‑axis will automatically treat the category data as dates.
            // Optional formatting can be applied via the NumberFormat property if supported.
            // chart.CategoryAxis.NumberFormat = "mm-dd-yyyy";

            // Save the workbook
            string outputPath = "DateAxisChart.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'. X‑axis displays date values.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
