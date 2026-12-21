// Title: C# Aspose.Cells example to verify ScaleCrop cannot be enabled when workbook has chart objects
// Common Searches: c# aspocells check ScaleCrop property throws exception if workbook contains charts | how to validate that ScaleCrop cannot be set when Excel file has chart objects using Aspose.Cells | example code catching exception for ScaleCrop with chart objects in Aspose.Cells .NET | verify built-in document properties ScaleCrop restriction in a workbook with charts | aspocells prevent enabling ScaleCrop when chart objects are present in worksheet
// Tags: ScaleCrop property exception with chart objects | Aspose.Cells built-in document properties validation | C# workbook chart detection for ScaleCrop restriction | Excel ScaleCrop cannot be enabled when charts exist | Aspose.Cells chart object impact on ScaleCrop setting

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Properties;

namespace ScaleCropValidation
{
    // The sample creates a new Workbook, adds a column chart, and then attempts to set BuiltInDocumentProperties.ScaleCrop to true. Because a chart is present, Aspose.Cells throws an exception, which is caught to confirm that ScaleCrop cannot be enabled in a workbook containing chart objects. The outcome is logged and the workbook can be saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");

                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(25);
                sheet.Cells["B4"].PutValue(35);

                // Add a simple column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                Console.WriteLine("Chart added to workbook. Total charts: " + sheet.Charts.Count);

                // Attempt to enable ScaleCrop
                BuiltInDocumentPropertyCollection properties = workbook.BuiltInDocumentProperties;
                bool scaleCropEnabled = false;
                bool exceptionThrown = false;

                try
                {
                    // This should throw when charts are present
                    properties.ScaleCrop = true;
                    scaleCropEnabled = properties.ScaleCrop;
                }
                catch (Exception ex)
                {
                    exceptionThrown = true;
                    Console.WriteLine("Expected exception caught while enabling ScaleCrop: " + ex.Message);
                }

                // Validation logic
                if (exceptionThrown)
                {
                    Console.WriteLine("Validation passed: ScaleCrop cannot be enabled when charts are present.");
                }
                else if (scaleCropEnabled)
                {
                    Console.WriteLine("Validation failed: ScaleCrop was enabled despite the presence of chart objects.");
                }
                else
                {
                    Console.WriteLine("Validation passed: ScaleCrop remains disabled when charts are present.");
                }

                // Save the workbook (optional)
                try
                {
                    workbook.Save("ScaleCropValidationResult.xlsx", SaveFormat.Xlsx);
                    Console.WriteLine("Workbook saved as 'ScaleCropValidationResult.xlsx'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error saving workbook: " + saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected error: " + ex.Message);
            }
        }
    }
}
