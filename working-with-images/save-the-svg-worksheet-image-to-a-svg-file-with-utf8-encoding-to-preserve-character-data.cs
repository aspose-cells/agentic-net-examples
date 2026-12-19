// Title: Save an Excel worksheet as an SVG file with UTF‑8 encoding using Aspose.Cells in C#
// Common Searches: C# code to export an Aspose.Cells worksheet to SVG preserving Unicode characters | How to write SVG output from Aspose.Cells to a UTF‑8 file without BOM | Aspose.Cells render worksheet to SVG memory stream then save as UTF‑8 file | Export Excel sheet to SVG with multilingual text using Aspose.Cells .NET | Save worksheet as SVG using ImageOrPrintOptions and SheetRender in C#
// Tags: Aspose.Cells SVG export C# | ImageOrPrintOptions Unicode SVG | SheetRender to SVG memory stream | UTF-8 encoding for SVG file | multilingual Excel to SVG conversion

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SvgWorksheetExport
{
    // The example creates a Workbook, fills cells with multilingual text, configures ImageOrPrintOptions for SVG output, renders the worksheet to a MemoryStream via SheetRender, converts the stream bytes to a UTF‑8 string, and writes the SVG content to a .svg file using UTF8Encoding without a BOM.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with Unicode data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data containing characters from different languages
                sheet.Cells["A1"].PutValue("English: Hello World");
                sheet.Cells["A2"].PutValue("中文: 你好世界");          // Chinese
                sheet.Cells["A3"].PutValue("العربية: مرحبا بالعالم"); // Arabic
                sheet.Cells["A4"].PutValue("हिन्दी: नमस्ते दुनिया"); // Hindi
                sheet.Cells["A5"].PutValue("😀 Emoji Test");        // Emoji

                // Adjust column width for better visibility
                sheet.AutoFitColumns();

                // -----------------------------------------------------------------
                // 2. Configure ImageOrPrintOptions for SVG output
                // -----------------------------------------------------------------
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                    OnePagePerSheet = true
                };

                // -----------------------------------------------------------------
                // 3. Render the worksheet to a memory stream (SVG content)
                // -----------------------------------------------------------------
                SheetRender renderer = new SheetRender(sheet, options);
                using (MemoryStream svgStream = new MemoryStream())
                {
                    // Render the first (and only) page of the sheet
                    renderer.ToImage(0, svgStream);

                    // Ensure the stream is positioned at the beginning
                    svgStream.Position = 0;

                    // Read the raw bytes and convert to a UTF‑8 string
                    string svgContent = Encoding.UTF8.GetString(svgStream.ToArray());

                    // -----------------------------------------------------------------
                    // 4. Write the SVG string to a file using UTF‑8 encoding
                    // -----------------------------------------------------------------
                    string outputPath = Path.Combine(Environment.CurrentDirectory, "WorksheetOutput.svg");
                    File.WriteAllText(outputPath, svgContent, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));

                    Console.WriteLine($"SVG worksheet saved successfully to: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the worksheet to SVG:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
