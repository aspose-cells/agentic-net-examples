using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using System.Drawing;

namespace AsposeCellsDataBarHtmlVerification
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate sample numeric data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample values – the range will be A2:A6
                double[] values = { 10, 30, 55, 80, 100 };
                for (int i = 0; i < values.Length; i++)
                {
                    cells[i + 1, 0].PutValue(values[i]); // Column A (index 0), rows start at 1 (A2)
                }

                // -----------------------------------------------------------------
                // 2. Add a DataBar conditional formatting to the range A2:A6
                // -----------------------------------------------------------------
                // Create a conditional formatting collection for the range
                int cfIndex = sheet.ConditionalFormattings.Add();
                FormatConditionCollection cf = sheet.ConditionalFormattings[cfIndex];

                // Apply to A2:A6
                cf.AddArea(new CellArea
                {
                    StartRow = 1,
                    EndRow = values.Length,
                    StartColumn = 0,
                    EndColumn = 0
                });

                // Add a DataBar condition
                int conditionIndex = cf.AddCondition(FormatConditionType.DataBar);
                FormatCondition condition = cf[conditionIndex];
                DataBar dataBar = condition.DataBar;
                dataBar.Color = Color.LightGreen;
                dataBar.MaxLength = 100; // percentage of the cell width
                dataBar.MinLength = 0;

                // -----------------------------------------------------------------
                // 3. Save the workbook as HTML
                // -----------------------------------------------------------------
                string htmlPath = "DataBarExport.html";
                workbook.Save(htmlPath, SaveFormat.Html);
                Console.WriteLine($"Workbook saved as HTML to '{htmlPath}'.");

                // -----------------------------------------------------------------
                // 4. Load the generated HTML and verify the bar lengths
                // -----------------------------------------------------------------
                if (!File.Exists(htmlPath))
                {
                    Console.WriteLine($"Error: HTML file '{htmlPath}' was not found.");
                    return;
                }

                string htmlContent = File.ReadAllText(htmlPath);

                // The HTML exporter creates a <div> inside each <td> that represents the data bar.
                // The width is expressed as a percentage (e.g., style="width:55%").
                var barInfo = new Dictionary<string, double>(); // cell address -> width percentage

                // Regex to find <td id="A2"> ... <div style="...width:55%..."> ... </div> ... </td>
                string tdPattern = @"<td[^>]*id\s*=\s*""(?<addr>[A-Z]+\d+)""[^>]*>(?<inner>.*?)</td>";
                var tdMatches = Regex.Matches(htmlContent, tdPattern, RegexOptions.Singleline | RegexOptions.IgnoreCase);
                foreach (Match tdMatch in tdMatches)
                {
                    string address = tdMatch.Groups["addr"].Value;
                    string innerHtml = tdMatch.Groups["inner"].Value;

                    // Look for a div with a width style inside this cell
                    var widthMatch = Regex.Match(innerHtml, @"width\s*:\s*(?<pct>\d+(\.\d+)?)\s*%", RegexOptions.IgnoreCase);
                    if (widthMatch.Success)
                    {
                        double pct = double.Parse(widthMatch.Groups["pct"].Value);
                        barInfo[address] = pct;
                    }
                }

                // -----------------------------------------------------------------
                // 5. Compute expected percentages and compare
                // -----------------------------------------------------------------
                double minValue = 0; // default for DataBar when not explicitly set
                double maxValue = double.MinValue;
                foreach (double v in values)
                    if (v > maxValue) maxValue = v;

                Console.WriteLine("\nVerification results:");
                bool allMatch = true;
                for (int i = 0; i < values.Length; i++)
                {
                    string addr = $"A{i + 2}"; // A2, A3, ...
                    double actualPct = barInfo.ContainsKey(addr) ? barInfo[addr] : -1;
                    double expectedPct = (values[i] - minValue) / (maxValue - minValue) * 100.0;

                    // Allow a small tolerance because of rounding in HTML (e.g., 0.5%)
                    double tolerance = 0.5;
                    bool match = Math.Abs(actualPct - expectedPct) <= tolerance;

                    Console.WriteLine($"{addr}: Value={values[i]}, Expected Width={expectedPct:F2}%, Actual Width={actualPct:F2}% -> {(match ? "OK" : "MISMATCH")}");
                    if (!match) allMatch = false;
                }

                if (allMatch)
                    Console.WriteLine("\nAll data bar widths match the expected values.");
                else
                    Console.WriteLine("\nSome data bar widths do NOT match the expected values. Review the HTML output.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // End of program
            // -----------------------------------------------------------------
        }
    }
}