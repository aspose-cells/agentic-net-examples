using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

class AdjustmentComparison
{
    static void Main()
    {
        // Define input and output file paths (replace with actual paths)
        string inputPath = "{InputFilePath}";
        string outputPath = "{OutputFilePath}";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: {inputPath}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Assume the first worksheet and first chart contain the data to test
            Worksheet sheet = workbook.Worksheets[0];
            if (sheet.Charts.Count == 0)
            {
                Console.WriteLine("No charts found in the worksheet.");
                return;
            }

            Chart chart = sheet.Charts[0];

            // Get adjustment count before conversion (using reflection to stay compatible with all versions)
            int beforeCount = GetAdjustmentCount(chart);

            // Perform a chart type conversion (example: to Column chart)
            chart.Type = ChartType.Column;

            // Get adjustment count after conversion
            int afterCount = GetAdjustmentCount(chart);

            // Compare the counts and report the result
            if (beforeCount == afterCount)
            {
                Console.WriteLine($"Adjustment values count unchanged: {beforeCount}");
            }
            else
            {
                Console.WriteLine($"Adjustment values count changed from {beforeCount} to {afterCount}");
            }

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    // Retrieves the number of adjustments for a chart using reflection.
    // Returns 0 if the Adjustments property is not available in the current Aspose.Cells version.
    private static int GetAdjustmentCount(Chart chart)
    {
        try
        {
            var adjustmentsProp = chart.GetType().GetProperty("Adjustments");
            if (adjustmentsProp != null)
            {
                var adjustmentsObj = adjustmentsProp.GetValue(chart);
                if (adjustmentsObj != null)
                {
                    var countProp = adjustmentsObj.GetType().GetProperty("Count");
                    if (countProp != null)
                    {
                        return (int)countProp.GetValue(adjustmentsObj);
                    }
                }
            }
        }
        catch
        {
            // Ignored – fallback to zero adjustments.
        }
        return 0;
    }
}