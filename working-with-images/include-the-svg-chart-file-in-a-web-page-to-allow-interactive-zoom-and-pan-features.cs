using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace AsposeCellsSvgWebDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for output files
                string outputFolder = Path.Combine(Directory.GetCurrentDirectory(), "output");
                Directory.CreateDirectory(outputFolder);
                string svgPath = Path.Combine(outputFolder, "chart.svg");
                string htmlPath = Path.Combine(outputFolder, "chart.html");

                // 1. Create a workbook with sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(80);
                sheet.Cells["A4"].PutValue("Banana");
                sheet.Cells["B4"].PutValue(150);

                // 2. Add a column chart based on the data
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";
                chart.Title.Text = "Fruit Sales";

                // 3. Render the chart (first page of the sheet) to SVG
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                    OnePagePerSheet = true,
                    // Fit the SVG to the viewport (obsolete property retained for compatibility)
                    SVGFitToViewPort = true
                };

                // Use SheetRender to render the worksheet (which contains the chart) to SVG
                SheetRender renderer = new SheetRender(sheet, options);
                // Render page 0 (the only page because OnePagePerSheet = true)
                renderer.ToImage(0, svgPath);
                Console.WriteLine($"SVG chart saved to: {svgPath}");

                // 4. Create an HTML page that embeds the SVG and adds zoom/pan support
                string htmlContent = GenerateHtmlWithSvgPanZoom(svgPath);
                File.WriteAllText(htmlPath, htmlContent);
                Console.WriteLine($"HTML page saved to: {htmlPath}");

                // 5. Optionally open the HTML page in the default browser
                OpenInDefaultBrowser(htmlPath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred: " + ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Generates an HTML string that embeds the given SVG file and adds simple zoom/pan
        /// functionality using the open‑source svg-pan-zoom library.
        /// </summary>
        /// <param name="svgFilePath">Full path to the SVG file.</param>
        /// <returns>HTML content.</returns>
        private static string GenerateHtmlWithSvgPanZoom(string svgFilePath)
        {
            try
            {
                // Ensure the SVG file exists before attempting to read it
                if (!File.Exists(svgFilePath))
                    throw new FileNotFoundException("SVG file not found.", svgFilePath);

                // Read the raw SVG content
                string svgContent = File.ReadAllText(svgFilePath);

                // Inline the SVG so that the script can manipulate it directly.
                // The svg-pan-zoom library is loaded from a CDN.
                return $@"
<!DOCTYPE html>
<html lang=""en"">
<head>
    <meta charset=""UTF-8"">
    <title>Aspose.Cells SVG Chart with Zoom & Pan</title>
    <style>
        html, body {{ height: 100%; margin: 0; overflow: hidden; }}
        #svgContainer {{ width: 100%; height: 100%; }}
    </style>
</head>
<body>
    <div id=""svgContainer"">
        {svgContent}
    </div>

    <!-- svg-pan-zoom library (MIT licensed) -->
    <script src=""https://cdnjs.cloudflare.com/ajax/libs/svg-pan-zoom/3.6.1/svg-pan-zoom.min.js""></script>
    <script>
        // Wait until the SVG element is available in the DOM
        document.addEventListener('DOMContentLoaded', function () {{
            var svgElement = document.querySelector('#svgContainer svg');
            if (!svgElement) {{
                console.error('SVG element not found.');
                return;
            }}

            // Initialize pan and zoom
            var panZoomInstance = svgPanZoom(svgElement, {{
                zoomEnabled: true,
                controlIconsEnabled: true,
                fit: true,
                center: true,
                minZoom: 0.5,
                maxZoom: 10,
                zoomScaleSensitivity: 0.2,
                beforeZoom: function(oldScale, newScale) {{ /* optional */ }},
                beforePan: function(oldPan, newPan) {{ /* optional */ }}
            }});

            // Optional: mouse wheel zoom (some browsers need this)
            svgElement.addEventListener('wheel', function (e) {{
                e.preventDefault();
                var delta = e.deltaY < 0 ? 1.1 : 0.9;
                panZoomInstance.zoomBy(delta);
            }});
        }});
    </script>
</body>
</html>";
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Failed to generate HTML with SVG: " + ex.Message);
                return $"<!-- Error generating HTML: {ex.Message} -->";
            }
        }

        /// <summary>
        /// Opens the specified file using the default system handler (browser for .html).
        /// </summary>
        /// <param name="filePath">Full path to the file.</param>
        private static void OpenInDefaultBrowser(string filePath)
        {
            try
            {
                var psi = new ProcessStartInfo
                {
                    FileName = filePath,
                    UseShellExecute = true
                };
                Process.Start(psi);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Unable to open the HTML file automatically: " + ex.Message);
            }
        }
    }
}