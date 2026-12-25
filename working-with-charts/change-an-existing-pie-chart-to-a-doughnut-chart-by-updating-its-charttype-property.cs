using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChangePieToDoughnut
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Ensure that "input.xlsx" exists in the working directory and contains at least one Pie chart.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Work with the first worksheet (adjust if needed).
                Worksheet worksheet = workbook.Worksheets[0];

                // Verify that the worksheet contains charts.
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("The worksheet does not contain any charts.");
                    return;
                }

                bool anyConversion = false;

                // Iterate through all charts in the worksheet.
                for (int i = 0; i < worksheet.Charts.Count; i++)
                {
                    Chart chart = worksheet.Charts[i];

                    // Check if the current chart is a Pie chart.
                    if (chart.Type == ChartType.Pie)
                    {
                        // Change the chart type to Doughnut.
                        chart.Type = ChartType.Doughnut;
                        anyConversion = true;
                        Console.WriteLine($"Chart at index {i} was a Pie chart and has been converted to a Doughnut chart.");
                    }
                }

                if (!anyConversion)
                {
                    Console.WriteLine("No Pie chart was found in the worksheet to convert.");
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}