using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace SvgAnimationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook with some data and a chart.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate cells with sample data
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["B3"].PutValue(45);
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["B4"].PutValue(25);
                sheet.Cells["A5"].PutValue("Apr");
                sheet.Cells["B5"].PutValue(60);

                // Add a simple column chart that will generate <path> elements in SVG
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";
                chart.Title.Text = "Quarterly Sales";

                // ------------------------------------------------------------
                // 2. Export the worksheet to SVG using Aspose.Cells.
                // ------------------------------------------------------------
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                    OnePagePerSheet = true,
                    // Fit the generated SVG to the viewport (optional but useful)
                    SVGFitToViewPort = true // Obsolete but still functional; kept for compatibility
                };

                // Render to a memory stream so we can manipulate the SVG text directly
                SheetRender renderer = new SheetRender(sheet, options);
                using (MemoryStream svgStream = new MemoryStream())
                {
                    // Export the first (and only) page
                    renderer.ToImage(0, svgStream);
                    svgStream.Position = 0;

                    // Read the SVG content as a string
                    string originalSvg;
                    using (StreamReader reader = new StreamReader(svgStream))
                    {
                        originalSvg = reader.ReadToEnd();
                    }

                    // ------------------------------------------------------------
                    // 3. Insert SMIL animation into each <path> element.
                    // ------------------------------------------------------------
                    XDocument svgDoc = XDocument.Parse(originalSvg);
                    XNamespace svgNs = "http://www.w3.org/2000/svg";

                    var pathElements = svgDoc
                        .Descendants(svgNs + "path")
                        .Where(p => (string)p.Attribute("stroke") != null)
                        .ToList();

                    if (!pathElements.Any())
                    {
                        Console.WriteLine("No <path> elements with a stroke attribute were found. " +
                                          "The generated SVG may not contain vector shapes to animate.");
                    }
                    else
                    {
                        foreach (var path in pathElements)
                        {
                            // Ensure the path has a dash array for the animation effect
                            if (path.Attribute("stroke-dasharray") == null)
                            {
                                path.SetAttributeValue("stroke-dasharray", "100");
                            }

                            // Create an <animate> element that animates the stroke-dashoffset.
                            XElement animate = new XElement(svgNs + "animate",
                                new XAttribute("attributeName", "stroke-dashoffset"),
                                new XAttribute("from", "100"),
                                new XAttribute("to", "0"),
                                new XAttribute("dur", "4s"),
                                new XAttribute("repeatCount", "indefinite")
                            );

                            path.Add(animate);
                        }

                        Console.WriteLine($"Added SMIL animation to {pathElements.Count} <path> element(s).");
                    }

                    // ------------------------------------------------------------
                    // 4. Save the modified SVG to a file.
                    // ------------------------------------------------------------
                    string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "AnimatedWorksheet.svg");
                    try
                    {
                        svgDoc.Save(outputPath);
                        Console.WriteLine($"Animated SVG saved to: {outputPath}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("Error saving SVG file: " + ex.Message);
                    }
                }

                // ------------------------------------------------------------
                // 5. Optional: Open the SVG in the default viewer (Windows only).
                // ------------------------------------------------------------
                try
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = "AnimatedWorksheet.svg",
                        UseShellExecute = true
                    });
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Unable to automatically open the SVG file: " + ex.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred: " + ex.Message);
            }
        }
    }
}