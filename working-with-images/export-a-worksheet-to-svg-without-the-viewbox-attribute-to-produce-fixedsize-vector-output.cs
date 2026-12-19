// Title: Export an Excel worksheet to a fixed‑size SVG without a viewBox using Aspose.Cells for .NET (C#)
// Common Searches: C# export Excel sheet to SVG without viewBox Aspose.Cells | how to disable viewBox when saving worksheet as SVG with Aspose.Cells .NET | Aspose.Cells generate fixed size SVG from workbook C# | remove viewBox attribute from SVG output using Aspose.Cells ImageOrPrintOptions | export multi‑page worksheet to separate SVG files Aspose.Cells C# | set SVGFitToViewPort false Aspose.Cells example
// Tags: Aspose.Cells ImageOrPrintOptions SVGFitToViewPort | Excel to SVG fixed size Aspose.Cells | disable viewBox Aspose.Cells SVG export | SheetRender export worksheet to SVG C# | generate SVG without viewBox Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportWorksheetToSvgFixedSize
{
    // The sample loads or creates a workbook, configures ImageOrPrintOptions with ImageType set to Svg and SVGFitToViewPort set to false to suppress the viewBox attribute, and uses SheetRender to export each page of the first worksheet to separate SVG files. It then verifies that the produced SVG files do not contain a viewBox, delivering fixed‑size vector output.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputSvgPath = "output.svg";

            try
            {
                // ------------------------------------------------------------
                // 1. Load or create a workbook
                // ------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleSheet";
                    ws.Cells["A1"].PutValue("Aspose.Cells SVG Export Demo");
                    ws.Cells["A2"].PutValue("Fixed‑size vector output without viewBox");
                    ws.Cells["B4"].PutValue(123.45);
                    ws.Cells["C5"].PutValue(DateTime.Now);
                    Console.WriteLine("Created a new workbook with sample data.");
                }

                // ------------------------------------------------------------
                // 2. Configure SVG export options (use obsolete property to disable viewBox)
                // ------------------------------------------------------------
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                    OnePagePerSheet = true,
                    SVGFitToViewPort = false // disables viewBox generation
                };

                // ------------------------------------------------------------
                // 3. Render the first worksheet to SVG
                // ------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                SheetRender renderer = new SheetRender(sheet, options);

                for (int page = 0; page < renderer.PageCount; page++)
                {
                    string pagePath = page == 0 ? outputSvgPath : $"output_page{page + 1}.svg";
                    renderer.ToImage(page, pagePath);
                    Console.WriteLine($"Saved SVG page {page + 1} to \"{pagePath}\".");
                }

                // ------------------------------------------------------------
                // 4. Verify that the generated SVG does NOT contain a viewBox attribute
                // ------------------------------------------------------------
                if (File.Exists(outputSvgPath))
                {
                    try
                    {
                        string svgContent = File.ReadAllText(outputSvgPath);
                        bool containsViewBox = svgContent.Contains("viewBox", StringComparison.OrdinalIgnoreCase);
                        Console.WriteLine();
                        Console.WriteLine("Verification:");
                        Console.WriteLine(containsViewBox
                            ? "The SVG file contains a viewBox attribute (unexpected)."
                            : "The SVG file does NOT contain a viewBox attribute (expected).");

                        Console.WriteLine();
                        Console.WriteLine("First 200 characters of the SVG output:");
                        Console.WriteLine(svgContent.Substring(0, Math.Min(200, svgContent.Length)));
                    }
                    catch (Exception readEx)
                    {
                        Console.Error.WriteLine("Failed to read the generated SVG file:");
                        Console.Error.WriteLine(readEx.Message);
                    }
                }
                else
                {
                    Console.Error.WriteLine($"SVG file \"{outputSvgPath}\" was not created.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during SVG export:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.ExitCode = 1;
            }
        }
    }
}
