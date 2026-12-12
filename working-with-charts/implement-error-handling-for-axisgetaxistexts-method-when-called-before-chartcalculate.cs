// Title: C# example: catching the exception from Axis.GetAxisTexts when called before Chart.Calculate using Aspose.Cells
// Common Searches: C# Aspose.Cells get value axis labels without calling Chart.Calculate – which exception is thrown? | How to safely retrieve chart axis texts after invoking Chart.Calculate in Aspose.Cells .NET | Try‑catch pattern for Axis.GetAxisTexts in Aspose.Cells before chart calculation | Aspose.Cells chart.Calculate required before accessing axis texts – error handling example | What error occurs when calling GetAxisTexts on an uncalculated chart in Aspose.Cells
// Tags: Aspose.Cells chart calculation prerequisite | C# exception handling for chart axis retrieval | value axis label extraction Aspose.Cells .NET | chart axis text extraction after calculation | error handling pattern for Aspose.Cells charts

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook, adds a column chart with sample data, and demonstrates proper error handling by wrapping a call to chart.ValueAxis.GetAxisTexts() in a try‑catch block before invoking chart.Calculate(). After calling Chart.Calculate(), the axis texts are retrieved successfully and the workbook is saved as AxisTextsDemo.xlsx.
class Program
{
    static void Main()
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
        sheet.Cells["B2"].PutValue(8000);
        sheet.Cells["B3"].PutValue(4000);
        sheet.Cells["B4"].PutValue(-8000);

        // Add a column chart to the worksheet
        int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
        Chart chart = sheet.Charts[chartIndex];
        chart.NSeries.Add("B2:B4", true);          // Values
        chart.NSeries.CategoryData = "A2:A4";      // Categories

        // --------------------------------------------------------------------
        // 1. Attempt to retrieve axis texts BEFORE calling Chart.Calculate()
        // --------------------------------------------------------------------
        try
        {
            // This call is expected to fail because the chart has not been calculated yet.
            string[] labelsBefore = chart.ValueAxis.GetAxisTexts();

            // If no exception is thrown, we output the (unexpected) result.
            Console.WriteLine("Axis texts retrieved without calculation (unexpected):");
            foreach (string label in labelsBefore)
            {
                Console.WriteLine(label);
            }
        }
        catch (Exception ex)
        {
            // Expected path – capture and display the error details.
            Console.WriteLine("Expected error when calling GetAxisTexts before Chart.Calculate():");
            Console.WriteLine($"Exception type: {ex.GetType().FullName}");
            Console.WriteLine($"Message: {ex.Message}");
        }

        // ---------------------------------------------------------------
        // 2. Properly calculate the chart and then retrieve axis texts
        // ---------------------------------------------------------------
        chart.Calculate(); // Must be called before GetAxisTexts

        try
        {
            string[] labelsAfter = chart.ValueAxis.GetAxisTexts();
            Console.WriteLine("\nAxis texts after Chart.Calculate():");
            foreach (string label in labelsAfter)
            {
                Console.WriteLine(label);
            }
        }
        catch (Exception ex)
        {
            // Any exception here would indicate an unexpected failure.
            Console.WriteLine("\nUnexpected error after Chart.Calculate():");
            Console.WriteLine($"Exception type: {ex.GetType().FullName}");
            Console.WriteLine($"Message: {ex.Message}");
        }

        // Save the workbook to verify that the chart is correctly created.
        workbook.Save("AxisTextsDemo.xlsx", SaveFormat.Xlsx);
        Console.WriteLine("\nWorkbook saved as 'AxisTextsDemo.xlsx'.");
    }
}
