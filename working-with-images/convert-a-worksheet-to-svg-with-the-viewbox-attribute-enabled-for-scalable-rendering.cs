using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorksheetToSvgWithViewBox
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input Excel file. Change as needed.
            string inputPath = "input.xlsx";
            // Path for the generated SVG file.
            string outputPath = "output.svg";

            // Ensure Aspose.Cells license is applied if a license file is present.
            ApplyLicenseIfExists();

            // Load or create a workbook.
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                // Create a sample workbook when the input file does not exist.
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleSheet";

                ws.Cells["A1"].PutValue("Product");
                ws.Cells["B1"].PutValue("Quantity");
                ws.Cells["A2"].PutValue("Apple");
                ws.Cells["B2"].PutValue(120);
                ws.Cells["A3"].PutValue("Orange");
                ws.Cells["B3"].PutValue(85);
                ws.Cells["A4"].PutValue("Banana");
                ws.Cells["B4"].PutValue(150);

                Console.WriteLine("Created a sample workbook because the input file was not found.");
            }

            // Configure SVG rendering options.
            // Using the modern SvgImageOptions class (non‑obsolete) to enable viewBox.
            SvgImageOptions svgOptions = new SvgImageOptions
            {
                // When true, Aspose.Cells adds a viewBox attribute to the generated SVG,
                // allowing the image to scale proportionally.
                FitToViewPort = true,

                // Optional: set a CSS prefix if you need to avoid style collisions.
                // CssPrefix = "myPrefix_"
            };

            // Render the first worksheet (index 0) to SVG.
            try
            {
                // WorkbookRender works with SvgImageOptions directly.
                WorkbookRender renderer = new WorkbookRender(workbook, svgOptions);
                renderer.ToImage(0, outputPath);

                Console.WriteLine($"Worksheet successfully rendered to SVG with viewBox enabled: \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during SVG rendering:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Attempts to set a license for Aspose.Cells if a license file named "Aspose.Cells.lic"
        /// exists in the same directory as the executable.
        /// </summary>
        private static void ApplyLicenseIfExists()
        {
            try
            {
                string licensePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Aspose.Cells.lic");
                if (File.Exists(licensePath))
                {
                    License license = new License();
                    license.SetLicense(licensePath);
                    Console.WriteLine("Aspose.Cells license applied.");
                }
                else
                {
                    Console.WriteLine("License file not found. Running in evaluation mode (watermarks may appear).");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to apply Aspose.Cells license:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}