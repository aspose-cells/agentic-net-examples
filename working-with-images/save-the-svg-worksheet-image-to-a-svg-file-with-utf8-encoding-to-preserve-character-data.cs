using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace SvgWorksheetExport
{
    class Program
    {
        /// <summary>
        /// Saves the first worksheet of a workbook as an SVG file using UTF‑8 encoding.
        /// The SVG content is rendered via SheetRender and written explicitly with UTF‑8
        /// to guarantee that all Unicode characters are preserved.
        /// </summary>
        /// <param name="args">
        /// args[0] – path to the source Excel file (e.g., "input.xlsx").
        /// args[1] – path to the destination SVG file (e.g., "output.svg").
        /// If arguments are omitted, the program creates a sample workbook in memory.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                string inputPath;
                string outputPath;

                if (args.Length >= 2)
                {
                    inputPath = args[0];
                    outputPath = args[1];
                }
                else
                {
                    // No arguments – create a sample workbook with Unicode data.
                    inputPath = null;
                    outputPath = "SampleWorksheet.svg";
                    Console.WriteLine("No input arguments supplied. A sample workbook will be created in memory.");
                }

                // -----------------------------------------------------------------
                // 1. Load or create the workbook
                // -----------------------------------------------------------------
                Workbook workbook;
                if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    // Create a simple workbook with Unicode characters to demonstrate UTF‑8 handling.
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "UnicodeDemo";

                    // Populate cells with various Unicode strings.
                    ws.Cells["A1"].PutValue("English");
                    ws.Cells["B1"].PutValue("中文 (Chinese)");
                    ws.Cells["A2"].PutValue("Русский (Russian)");
                    ws.Cells["B2"].PutValue("العربية (Arabic)");
                    ws.Cells["A3"].PutValue("😀 Emoji");
                }

                // -----------------------------------------------------------------
                // 2. Configure rendering options for SVG output
                // -----------------------------------------------------------------
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg, // Request SVG format
                    OnePagePerSheet = true                         // Render the whole sheet as a single page
                    // SvgCssPrefix is obsolete; omitted for clarity
                };

                // -----------------------------------------------------------------
                // 3. Render the first worksheet to a memory stream
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                SheetRender renderer = new SheetRender(sheet, options);

                // Ensure there is at least one page.
                if (renderer.PageCount == 0)
                {
                    Console.WriteLine("The worksheet produced no pages to render.");
                    return;
                }

                using (MemoryStream svgStream = new MemoryStream())
                {
                    // Render page 0 (the only page because OnePagePerSheet = true)
                    renderer.ToImage(0, svgStream);

                    // Reset stream position for reading.
                    svgStream.Position = 0;

                    // -----------------------------------------------------------------
                    // 4. Read the SVG XML as a UTF‑8 string
                    // -----------------------------------------------------------------
                    string svgContent;
                    using (StreamReader reader = new StreamReader(svgStream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true))
                    {
                        svgContent = reader.ReadToEnd();
                    }

                    // -----------------------------------------------------------------
                    // 5. Write the SVG content to the target file using UTF‑8 encoding
                    // -----------------------------------------------------------------
                    File.WriteAllText(outputPath, svgContent, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));

                    Console.WriteLine($"SVG file successfully saved to \"{Path.GetFullPath(outputPath)}\"");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while exporting the worksheet to SVG:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}