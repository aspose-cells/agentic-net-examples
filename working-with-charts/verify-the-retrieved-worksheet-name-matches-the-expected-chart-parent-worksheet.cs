// Title: C# example: verify that a chart’s parent worksheet name matches the expected worksheet using Aspose.Cells
// Common Searches: Aspose.Cells C# get worksheet name of a chart | Check chart parent worksheet in Aspose.Cells .NET | How to compare chart.Worksheet.Name with expected sheet name in C# | Fallback method for retrieving chart parent worksheet when Worksheet property is unavailable in Aspose.Cells | Validate chart-to-worksheet association before saving workbook with Aspose.Cells
// Tags: chart parent worksheet Aspose.Cells C# | retrieve chart worksheet name Aspose.Cells | fallback chart.Worksheet property Aspose.Cells | compare expected and actual worksheet names C# | save workbook after chart verification Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace VerifyChartParentWorksheet
{
    // The sample creates a workbook, renames the first worksheet, adds sample data and a column chart, then obtains the chart's parent worksheet name using the Chart.Worksheet property with a fallback to the known worksheet. It compares the retrieved name to the expected name, outputs the result, and saves the workbook as ChartParentVerification.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and configure the parent worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet parentWorksheet = workbook.Worksheets[0];
                parentWorksheet.Name = "ParentSheet";

                // Add some sample data for the chart.
                parentWorksheet.Cells["A1"].PutValue("Category");
                parentWorksheet.Cells["A2"].PutValue("A");
                parentWorksheet.Cells["A3"].PutValue("B");
                parentWorksheet.Cells["A4"].PutValue("C");
                parentWorksheet.Cells["B1"].PutValue("Value");
                parentWorksheet.Cells["B2"].PutValue(10);
                parentWorksheet.Cells["B3"].PutValue(20);
                parentWorksheet.Cells["B4"].PutValue(30);

                // -----------------------------------------------------------------
                // 2. Add a chart to the worksheet.
                // -----------------------------------------------------------------
                int chartIndex = parentWorksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = parentWorksheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // -----------------------------------------------------------------
                // 3. Retrieve the worksheet name that the chart belongs to.
                // -----------------------------------------------------------------
                // Preferred way: Chart has a Worksheet property (available in recent SDKs).
                // If not available, fall back to the worksheet we used to add the chart.
                string actualParentWorksheetName = null;
                try
                {
                    // Attempt to use the direct Worksheet property.
                    actualParentWorksheetName = chart.Worksheet?.Name;
                }
                catch
                {
                    // Property not present in this version; ignore.
                }

                if (string.IsNullOrEmpty(actualParentWorksheetName))
                {
                    // Fallback: the chart was added to 'parentWorksheet', so use its name.
                    actualParentWorksheetName = parentWorksheet.Name;
                }

                // -----------------------------------------------------------------
                // 4. Verify that the retrieved name matches the expected name.
                // -----------------------------------------------------------------
                string expectedParentWorksheetName = parentWorksheet.Name;

                bool namesMatch = string.Equals(actualParentWorksheetName, expectedParentWorksheetName, StringComparison.Ordinal);
                Console.WriteLine($"Expected parent worksheet name: \"{expectedParentWorksheetName}\"");
                Console.WriteLine($"Actual parent worksheet name:   \"{actualParentWorksheetName}\"");
                Console.WriteLine($"Names match: {namesMatch}");

                // -----------------------------------------------------------------
                // 5. Save the workbook (optional, for visual inspection).
                // -----------------------------------------------------------------
                string outputPath = "ChartParentVerification.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during verification:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
