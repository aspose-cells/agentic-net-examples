// Title: Generate a CSV audit of chart axis types and tick label directions in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells extract chart axis type and tick label direction | How to export Excel chart axis properties to CSV with Aspose.Cells .NET | Iterate workbook charts and list CategoryAxis and ValueAxis details using Aspose.Cells | Save chart axis information from an Excel file to a CSV report in C# | Retrieve tick label direction of chart axes programmatically with Aspose.Cells
// Tags: Aspose.Cells export chart axis properties to CSV | C# enumerate workbook charts axis type | Aspose.Cells retrieve tick label direction | Excel chart axis audit report .NET | chart axis extraction Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartAxisAuditReport
{
    // The example loads an Excel workbook with Aspose.Cells, walks through each worksheet and its charts, captures the CategoryAxis and ValueAxis types (including linear, logarithmic, or category) and the tick label direction, assembles this data into a CSV format, prints the report to the console, and writes it to a file named ChartAxisAuditReport.csv.
    class Program
    {
        static void Main(string[] args)
        {
            // Resolve input file
            string inputPath = args.Length > 0 ? args[0] : "Sample.xlsx";
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Load workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Prepare CSV builder
            var csvBuilder = new StringBuilder();
            csvBuilder.AppendLine("Worksheet,ChartIndex,ChartName,AxisName,AxisType,TickLabelDirection");

            bool anyChartFound = false;

            // Iterate through worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Iterate through charts in the worksheet
                for (int i = 0; i < sheet.Charts.Count; i++)
                {
                    Chart chart = sheet.Charts[i];
                    anyChartFound = true;

                    try
                    {
                        // Local helper to process a single axis
                        void ProcessAxis(string axisLabel, Axis axis)
                        {
                            if (axis == null) return;

                            // Determine axis type
                            string axisType = axisLabel.Contains("Category")
                                ? axis.CategoryType.ToString()
                                : (axis.IsLogarithmic ? "Logarithmic" : "Linear");

                            // Get tick label direction (default to Horizontal if not set)
                            ChartTextDirectionType direction = axis.TickLabels?.DirectionType ?? ChartTextDirectionType.Horizontal;

                            // Append CSV line
                            csvBuilder.AppendLine($"{Escape(sheet.Name)},{i},{Escape(chart.Name)},{axisLabel},{axisType},{direction}");
                        }

                        // Process primary axes
                        ProcessAxis("CategoryAxis", chart.CategoryAxis);
                        ProcessAxis("ValueAxis", chart.ValueAxis);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing chart at sheet \"{sheet.Name}\", index {i}: {ex.Message}");
                    }
                }
            }

            if (!anyChartFound)
            {
                Console.WriteLine("No charts were found in the workbook.");
                return;
            }

            // Output to console
            Console.WriteLine("Chart Axis Audit Report:");
            Console.WriteLine(csvBuilder.ToString());

            // Save CSV file
            string outputPath = Path.Combine(
                Path.GetDirectoryName(Path.GetFullPath(inputPath)) ?? Environment.CurrentDirectory,
                "ChartAxisAuditReport.csv");

            try
            {
                File.WriteAllText(outputPath, csvBuilder.ToString(), Encoding.UTF8);
                Console.WriteLine($"Report saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write report file: {ex.Message}");
            }
        }

        private static string Escape(string field)
        {
            if (field == null) return "";
            if (field.Contains(",") || field.Contains("\"") || field.Contains("\n") || field.Contains("\r"))
            {
                return $"\"{field.Replace("\"", "\"\"")}\"";
            }
            return field;
        }
    }
}
