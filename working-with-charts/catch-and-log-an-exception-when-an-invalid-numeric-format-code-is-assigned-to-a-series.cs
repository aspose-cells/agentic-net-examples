// Title: C# example: catching and logging a CellsException when an invalid ValuesFormatCode is set on a chart series with Aspose.Cells
// Common Searches: C# Aspose.Cells catch CellsException for invalid chart series format string | log error when assigning wrong ValuesFormatCode to a chart series using Aspose.Cells | enable CheckCustomNumberFormat and handle format code errors in Aspose.Cells charts | write exception details to a text file after chart series formatting failure in .NET | Aspose.Cells chart series numeric format validation example for .NET developers
// Tags: chart series ValuesFormatCode error handling Aspose.Cells | strict custom number format checking Aspose.Cells | log CellsException details to file C# | invalid numeric format code exception Aspose.Cells | chart series formatting exception logging

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook, turns on strict custom number format checking, adds a column chart, and deliberately assigns an invalid ValuesFormatCode to the first series. Because CheckCustomNumberFormat is true, Aspose.Cells throws a CellsException, which is caught, logged to the console and appended to an error_log.txt file, with a fallback catch for any other exceptions. The workbook is then saved, demonstrating that the chart remains valid after handling the error.
class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Enable strict checking for custom number formats.
        // When true, assigning an invalid format string throws a CellsException.
        workbook.Settings.CheckCustomNumberFormat = true;

        // Get the first worksheet
        Worksheet sheet = workbook.Worksheets[0];

        // Populate some sample data for the chart
        sheet.Cells["A1"].PutValue("Category");
        sheet.Cells["A2"].PutValue("A");
        sheet.Cells["A3"].PutValue("B");
        sheet.Cells["A4"].PutValue("C");
        sheet.Cells["B1"].PutValue("Value");
        sheet.Cells["B2"].PutValue(0.25);
        sheet.Cells["B3"].PutValue(0.5);
        sheet.Cells["B4"].PutValue(0.75);

        // Add a column chart to the worksheet
        int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
        Chart chart = sheet.Charts[chartIndex];

        // Set the data range for the series
        chart.NSeries.Add("B2:B4", true);
        chart.NSeries.CategoryData = "A2:A4";

        // Attempt to assign an invalid numeric format code to the series.
        // This should raise a CellsException because CheckCustomNumberFormat is true.
        try
        {
            // Intentionally invalid format string
            chart.NSeries[0].ValuesFormatCode = "invalid_format@@@";

            // If no exception is thrown, log a warning (this would be unexpected)
            Console.WriteLine("Warning: Invalid format string was accepted without error.");
        }
        catch (CellsException ex)
        {
            // Log the expected exception details
            string logEntry = $"[{DateTime.Now}] CellsException while setting ValuesFormatCode: {ex.Message}";
            Console.WriteLine(logEntry);
            File.AppendAllText("error_log.txt", logEntry + Environment.NewLine);
        }
        catch (Exception ex)
        {
            // Log any other unexpected exceptions
            string logEntry = $"[{DateTime.Now}] Unexpected exception ({ex.GetType().Name}): {ex.Message}";
            Console.WriteLine(logEntry);
            File.AppendAllText("error_log.txt", logEntry + Environment.NewLine);
        }

        // Save the workbook to verify that the chart is still valid
        string outputFile = "SeriesInvalidFormatDemo.xlsx";
        workbook.Save(outputFile);
        Console.WriteLine($"Workbook saved to '{outputFile}'.");
    }
}
