using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace AsposeCellsSvgRotateDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output SVG file
                string outputSvgPath = "RotatedChart.svg";

                // 1. Create a new workbook and add sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header
                sheet.Cells["A1"].PutValue("Year");
                sheet.Cells["B1"].PutValue("Sales");

                // Data
                sheet.Cells["A2"].PutValue(2019);
                sheet.Cells["A3"].PutValue(2020);
                sheet.Cells["A4"].PutValue(2021);
                sheet.Cells["A5"].PutValue(2022);

                sheet.Cells["B2"].PutValue(4500);
                sheet.Cells["B3"].PutValue(4900);
                sheet.Cells["B4"].PutValue(5200);
                sheet.Cells["B5"].PutValue(6100);

                // 2. Create a line chart based on the data
                int chartIndex = sheet.Charts.Add(ChartType.Line, 6, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.SetChartDataRange("A1:B5", true);

                // 3. Prepare SVG rendering options
                SvgImageOptions svgOptions = new SvgImageOptions
                {
                    // Use a known CSS prefix so we can target the chart via CSS if needed
                    CssPrefix = "mychart-"
                };

                // 4. Render the chart to an in‑memory SVG
                using (MemoryStream svgStream = new MemoryStream())
                {
                    // Render chart to the stream with the specified options
                    chart.ToImage(svgStream, svgOptions);
                    svgStream.Position = 0;

                    // 5. Read the generated SVG content as text
                    string svgContent;
                    using (StreamReader reader = new StreamReader(svgStream))
                    {
                        svgContent = reader.ReadToEnd();
                    }

                    // 6. Inject a CSS rotate transform into the opening <svg> tag
                    const string svgTag = "<svg";
                    int svgTagPos = svgContent.IndexOf(svgTag, StringComparison.Ordinal);
                    if (svgTagPos >= 0)
                    {
                        int endTagPos = svgContent.IndexOf('>', svgTagPos);
                        if (endTagPos > svgTagPos)
                        {
                            string before = svgContent.Substring(0, endTagPos);
                            string after = svgContent.Substring(endTagPos);
                            string styleAttribute = " style=\"transform:rotate(45deg); transform-origin:50% 50%;\"";

                            if (!before.Contains("transform:rotate"))
                            {
                                before += styleAttribute;
                            }

                            svgContent = before + after;
                        }
                    }

                    // 7. Write the modified SVG to the output file
                    File.WriteAllText(outputSvgPath, svgContent);
                    Console.WriteLine($"SVG chart saved with 45° rotation at: {Path.GetFullPath(outputSvgPath)}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}