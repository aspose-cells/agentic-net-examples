using System;
using System.IO;
using System.Xml;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Charts;

namespace SvgAnimationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a workbook and populate it with sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Fill some cells
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(60);

                // Add a simple column chart to generate additional SVG path elements
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";
                chart.Title.Text = "Fruit Quantities";

                // 2. Configure SVG export options
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                    OnePagePerSheet = true,
                    SVGFitToViewPort = true // obsolete but still functional
                };

                // 3. Render the worksheet to an in‑memory SVG
                SheetRender renderer = new SheetRender(sheet, options);
                using (MemoryStream svgStream = new MemoryStream())
                {
                    renderer.ToImage(0, svgStream);
                    svgStream.Position = 0;

                    // 4. Load the SVG content into an XmlDocument
                    XmlDocument svgDoc = new XmlDocument
                    {
                        PreserveWhitespace = true // keep original formatting
                    };
                    using (StreamReader reader = new StreamReader(svgStream))
                    {
                        string svgXml = reader.ReadToEnd();
                        svgDoc.LoadXml(svgXml);
                    }

                    // 5. Prepare namespace manager for the SVG namespace
                    XmlNamespaceManager nsMgr = new XmlNamespaceManager(svgDoc.NameTable);
                    nsMgr.AddNamespace("svg", "http://www.w3.org/2000/svg");

                    // 6. Select all <path> elements
                    XmlNodeList pathNodes = svgDoc.SelectNodes("//svg:path", nsMgr);
                    if (pathNodes == null || pathNodes.Count == 0)
                    {
                        Console.WriteLine("No <path> elements were found in the generated SVG.");
                    }
                    else
                    {
                        Console.WriteLine($"Found {pathNodes.Count} <path> elements. Adding SMIL animations...");

                        foreach (XmlElement pathElem in pathNodes)
                        {
                            // Create an <animate> element that changes the stroke color over time
                            XmlElement animateElem = svgDoc.CreateElement("animate", "http://www.w3.org/2000/svg");
                            animateElem.SetAttribute("attributeName", "stroke");
                            animateElem.SetAttribute("from", "red");
                            animateElem.SetAttribute("to", "blue");
                            animateElem.SetAttribute("dur", "4s");
                            animateElem.SetAttribute("repeatCount", "indefinite");

                            // Append the animation as a child of the <path> element
                            pathElem.AppendChild(animateElem);
                        }

                        Console.WriteLine("SMIL animation elements added successfully.");
                    }

                    // 7. Save the modified SVG to a file
                    string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "animated_output.svg");
                    string outputDir = Path.GetDirectoryName(outputPath);
                    if (!Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    using (FileStream outFile = new FileStream(outputPath, FileMode.Create, FileAccess.Write))
                    {
                        svgDoc.Save(outFile);
                    }

                    Console.WriteLine($"Animated SVG saved to: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during SVG generation or animation:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}