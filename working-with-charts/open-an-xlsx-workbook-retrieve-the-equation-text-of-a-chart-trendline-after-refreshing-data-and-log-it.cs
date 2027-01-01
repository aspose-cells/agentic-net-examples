// Title: Extract and log chart trendline equation text from an XLSX workbook after data refresh using Aspose.Cells for .NET
// Common Searches: aspocells c# extract chart trendline equation after workbook.calculate | how to enable trendline DisplayEquation and read its equation text using Aspose.Cells | retrieve trendline datalabels text from Excel chart in .NET | iterate through all worksheets and charts to get trendline equations with Aspose.Cells | save modified workbook after updating trendline properties using Aspose.Cells
// Tags: Aspose.Cells chart trendline equation extraction | C# workbook formula recalculation Aspose.Cells | enable trendline DisplayEquation Aspose.Cells | extract trendline equation label Aspose.Cells | iterate worksheets charts series trendlines Aspose.Cells | save workbook with updated chart properties Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace TrendlineEquationExtractor
{
    // The sample loads an XLSX workbook with Aspose.Cells, recalculates all formulas, walks through each worksheet, chart, series, and trendline, forces the trendline's DisplayEquation flag on, recalculates the chart, reads the generated equation text from the trendline's DataLabels, writes detailed information to the console, and optionally saves the workbook with the updated chart settings.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: TrendlineEquationExtractor <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : null;

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Recalculate all formulas in the workbook (refresh data)
                workbook.CalculateFormula();

                // Iterate through all worksheets
                for (int wsIdx = 0; wsIdx < workbook.Worksheets.Count; wsIdx++)
                {
                    Worksheet sheet = workbook.Worksheets[wsIdx];

                    // Iterate through all charts in the worksheet
                    for (int chIdx = 0; chIdx < sheet.Charts.Count; chIdx++)
                    {
                        Chart chart = sheet.Charts[chIdx];

                        // Ensure the chart is up‑to‑date
                        chart.Calculate();

                        // Iterate through all series in the chart
                        for (int serIdx = 0; serIdx < chart.NSeries.Count; serIdx++)
                        {
                            Series series = chart.NSeries[serIdx];

                            // Iterate through all trendlines attached to the series
                            for (int tlIdx = 0; tlIdx < series.TrendLines.Count; tlIdx++)
                            {
                                Trendline trendline = series.TrendLines[tlIdx];

                                try
                                {
                                    // Make sure the equation is set to be displayed
                                    if (!trendline.DisplayEquation)
                                        trendline.DisplayEquation = true;

                                    // Recalculate chart so the label text is generated
                                    chart.Calculate();

                                    // Retrieve the equation text from the DataLabels object
                                    string equationText = trendline.DataLabels?.Text ?? string.Empty;

                                    // Log the result
                                    Console.WriteLine($"Worksheet: {sheet.Name}, Chart: {chart.Name ?? "Unnamed"}, Series: {serIdx}, Trendline: {tlIdx}");
                                    Console.WriteLine($"  Equation displayed: {trendline.DisplayEquation}");
                                    Console.WriteLine($"  Equation text: {(string.IsNullOrEmpty(equationText) ? "<none>" : equationText)}");
                                    Console.WriteLine();
                                }
                                catch (Exception innerEx)
                                {
                                    Console.WriteLine($"Error processing trendline (Series {serIdx}, Trendline {tlIdx}): {innerEx.Message}");
                                }
                            }
                        }
                    }
                }

                // Optionally save the workbook (e.g., if you changed any properties)
                if (!string.IsNullOrEmpty(outputPath))
                {
                    try
                    {
                        // Ensure the output directory exists
                        string outDir = Path.GetDirectoryName(outputPath);
                        if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                            Directory.CreateDirectory(outDir);

                        workbook.Save(outputPath, SaveFormat.Xlsx);
                        Console.WriteLine($"Workbook saved to: {outputPath}");
                    }
                    catch (Exception saveEx)
                    {
                        Console.WriteLine($"Error saving workbook: {saveEx.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
