using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPngRenderDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook, output images and README file
            string inputFile = "SampleWorkbook.xlsx";
            string outputFolder = "PngOutput";
            string readmeFile = "README.txt";

            try
            {
                // Ensure output directory exists
                if (!Directory.Exists(outputFolder))
                {
                    Directory.CreateDirectory(outputFolder);
                }

                // ------------------------------------------------------------
                // Step 1: Prepare a workbook (load existing or create a new one)
                // ------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(inputFile))
                {
                    workbook = new Workbook(inputFile);
                    Console.WriteLine($"Loaded workbook from \"{inputFile}\".");
                }
                else
                {
                    // Create a simple workbook with sample data
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "DemoSheet";

                    // Populate sample data
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Quantity");
                    sheet.Cells["C1"].PutValue("Price");
                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(120);
                    sheet.Cells["C2"].PutValue(0.5);
                    sheet.Cells["A3"].PutValue("Banana");
                    sheet.Cells["B3"].PutValue(85);
                    sheet.Cells["C3"].PutValue(0.3);
                    sheet.Cells["A4"].PutValue("Cherry");
                    sheet.Cells["B4"].PutValue(60);
                    sheet.Cells["C4"].PutValue(1.2);

                    // Save the workbook for future runs
                    workbook.Save(inputFile);
                    Console.WriteLine($"Created sample workbook and saved as \"{inputFile}\".");
                }

                // ------------------------------------------------------------
                // Step 2: Configure ImageOrPrintOptions for PNG rendering
                // ------------------------------------------------------------
                ImageOrPrintOptions pngOptions = new ImageOrPrintOptions
                {
                    // Set the output image type to PNG
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,

                    // Render the whole sheet on a single page (optional)
                    OnePagePerSheet = true,

                    // Set resolution (DPI) – higher values give better quality but larger files
                    HorizontalResolution = 300,
                    VerticalResolution = 300,

                    // Optional: set background color (transparent by default for PNG)
                    // BackgroundColor = System.Drawing.Color.Transparent,

                    // Optional: set page margins if needed (in points)
                    // PageMargins = new PageMargins { Top = 20, Bottom = 20, Left = 20, Right = 20 }
                };

                // ------------------------------------------------------------
                // Step 3: Create SheetRender and render each page to PNG
                // ------------------------------------------------------------
                Worksheet targetSheet = workbook.Worksheets[0];
                SheetRender renderer = new SheetRender(targetSheet, pngOptions);

                int pageCount = renderer.PageCount;
                Console.WriteLine($"Worksheet \"{targetSheet.Name}\" has {pageCount} page(s) to render.");

                // Keep track of generated image files for the README
                var generatedFiles = new StringBuilder();

                for (int pageIndex = 0; pageIndex < pageCount; pageIndex++)
                {
                    string outputFile = Path.Combine(outputFolder, $"Page_{pageIndex + 1}.png");
                    renderer.ToImage(pageIndex, outputFile);
                    Console.WriteLine($"Rendered page {pageIndex + 1} to \"{outputFile}\".");
                    generatedFiles.AppendLine($"- {outputFile}");
                }

                // ------------------------------------------------------------
                // Step 4: Generate README documenting the conversion steps
                // ------------------------------------------------------------
                var readmeBuilder = new StringBuilder();

                readmeBuilder.AppendLine("# PNG Worksheet Rendering Demo");
                readmeBuilder.AppendLine();
                readmeBuilder.AppendLine("## Overview");
                readmeBuilder.AppendLine("This demo shows how to convert an Excel worksheet to PNG images using Aspose.Cells for .NET. It also creates a README file that documents the conversion steps, the options used, and the generated output files.");
                readmeBuilder.AppendLine();
                readmeBuilder.AppendLine("## Steps Performed");
                readmeBuilder.AppendLine();
                readmeBuilder.AppendLine("1. **Workbook Preparation**");
                readmeBuilder.AppendLine($"   - Input file: `{inputFile}`");
                readmeBuilder.AppendLine("   - If the file does not exist, a new workbook with sample data is created and saved.");
                readmeBuilder.AppendLine();
                readmeBuilder.AppendLine("2. **Configure PNG Rendering Options**");
                readmeBuilder.AppendLine("   ```csharp");
                readmeBuilder.AppendLine("   ImageOrPrintOptions pngOptions = new ImageOrPrintOptions");
                readmeBuilder.AppendLine("   {");
                readmeBuilder.AppendLine("       ImageType = ImageType.Png,          // Output format");
                readmeBuilder.AppendLine("       OnePagePerSheet = true,            // Render whole sheet on one page");
                readmeBuilder.AppendLine("       HorizontalResolution = 300,        // DPI");
                readmeBuilder.AppendLine("       VerticalResolution = 300");
                readmeBuilder.AppendLine("   };");
                readmeBuilder.AppendLine("   ```");
                readmeBuilder.AppendLine();
                readmeBuilder.AppendLine("3. **Render Worksheet Pages**");
                readmeBuilder.AppendLine($"   - Target worksheet: `{targetSheet.Name}`");
                readmeBuilder.AppendLine($"   - Total pages: `{pageCount}`");
                readmeBuilder.AppendLine($"   - Images are saved to the folder `{outputFolder}` with names `Page_1.png`, `Page_2.png`, ...");
                readmeBuilder.AppendLine();
                readmeBuilder.AppendLine("4. **Generate README**");
                readmeBuilder.AppendLine("   - The README (this file) lists the steps, options, and generated PNG files.");
                readmeBuilder.AppendLine();
                readmeBuilder.AppendLine("## Rendered PNG Files");
                readmeBuilder.AppendLine(generatedFiles.ToString());

                // Write README to disk
                File.WriteAllText(readmeFile, readmeBuilder.ToString(), Encoding.UTF8);
                Console.WriteLine($"README generated at \"{readmeFile}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the PNG rendering process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}