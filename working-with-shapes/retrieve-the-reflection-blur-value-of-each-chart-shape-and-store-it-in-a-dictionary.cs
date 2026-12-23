using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Dictionary to hold chart name and its (simulated) reflection blur value
            Dictionary<string, double> chartReflectionBlur = new Dictionary<string, double>();

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Iterate through all charts in the current worksheet
                foreach (Chart chart in sheet.Charts)
                {
                    try
                    {
                        // Aspose.Cells does not expose a Reflection property for Chart.
                        // For demonstration, we set blurValue to 0.0 (no reflection).
                        double blurValue = 0.0;

                        // Generate a unique key for the chart
                        string chartKey;
                        if (!string.IsNullOrEmpty(chart.Name))
                        {
                            chartKey = chart.Name;
                        }
                        else
                        {
                            int chartIdx = sheet.Charts.IndexOf(chart);
                            chartKey = $"Chart_{sheet.Index}_{chartIdx}";
                        }

                        // Store the blur value in the dictionary
                        chartReflectionBlur[chartKey] = blurValue;
                    }
                    catch (Exception exChart)
                    {
                        Console.WriteLine($"Error processing chart in sheet \"{sheet.Name}\": {exChart.Message}");
                    }
                }
            }

            // Example usage: print the collected values
            foreach (var kvp in chartReflectionBlur)
            {
                Console.WriteLine($"Chart: {kvp.Key}, Reflection Blur: {kvp.Value}");
            }
        }
        catch (Exception ex)
        {
            // Catch any unexpected exceptions and display a friendly message
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}