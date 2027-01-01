// Title: Generate an Excel column chart as SVG with Aspose.Cells in C# and embed it in an interactive HTML page with zoom and pan
// Common Searches: C# Aspose.Cells export column chart to SVG and add zoom/pan in HTML | How to render an Excel chart to SVG using Aspose.Cells and make it interactive | Embedding Aspose.Cells generated SVG chart in a web page with JavaScript viewBox zoom | Create zoomable and pannable SVG chart from Excel data in .NET | Aspose.Cells chart to SVG then display with mouse wheel zoom in browser
// Tags: Aspose.Cells export chart to SVG | C# render Excel chart as SVG | interactive SVG zoom pan JavaScript | embed inline SVG in HTML page | chart viewBox manipulation script

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace AsposeCellsSvgChartWebDemo
{
    // The sample program creates a workbook with fruit‑sales data, adds a column chart, and uses Aspose.Cells to render the worksheet containing the chart to an SVG file. It then builds an HTML page that inlines the SVG markup and includes lightweight JavaScript that adjusts the SVG viewBox to provide mouse‑wheel zoom and click‑drag panning, producing an interactive chart that can be opened directly in a browser.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Sample rows
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1200);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(800);
                sheet.Cells["A4"].PutValue("Banana");
                sheet.Cells["B4"].PutValue(1500);

                // -----------------------------------------------------------------
                // 2. Add a column chart that uses the data above
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";
                chart.Title.Text = "Fruit Sales";

                // -----------------------------------------------------------------
                // 3. Render the chart to an SVG file
                // -----------------------------------------------------------------
                // Configure image options for SVG output
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                    OnePagePerSheet = true,
                    // Deprecated but still functional; kept for compatibility.
                    SVGFitToViewPort = true
                };

                // Render the worksheet (which contains the chart) to SVG.
                using (MemoryStream svgStream = new MemoryStream())
                {
                    SheetRender renderer = new SheetRender(sheet, imgOptions);
                    // Render the first (and only) page to the stream
                    renderer.ToImage(0, svgStream);
                    svgStream.Position = 0;

                    // Read the SVG content as text
                    string svgContent;
                    using (StreamReader reader = new StreamReader(svgStream, Encoding.UTF8))
                    {
                        svgContent = reader.ReadToEnd();
                    }

                    // Save the SVG to a file
                    string svgFilePath = Path.Combine(Environment.CurrentDirectory, "chart.svg");
                    File.WriteAllText(svgFilePath, svgContent, Encoding.UTF8);
                    Console.WriteLine($"SVG chart saved to: {svgFilePath}");

                    // -----------------------------------------------------------------
                    // 4. Create an HTML page that embeds the SVG and adds zoom/pan
                    // -----------------------------------------------------------------
                    string htmlTemplate = @"<!DOCTYPE html>
<html lang=""en"">
<head>
    <meta charset=""UTF-8"">
    <title>Interactive SVG Chart</title>
    <style>
        html, body {{ height: 100%; margin: 0; overflow: hidden; }}
        #svgContainer {{
            width: 100%; height: 100%;
            display: flex; justify-content: center; align-items: center;
            background-color: #f0f0f0;
        }}
        svg {{ border: 1px solid #ccc; }}
    </style>
</head>
<body>
    <div id=""svgContainer"">
        <!-- Inline the SVG so that we can manipulate it with JS -->
        {0}
    </div>

    <script>
        // Simple pan & zoom implementation
        const svg = document.querySelector('svg');
        let viewBox = svg.getAttribute('viewBox').split(' ').map(Number);
        let isPanning = false;
        let startX, startY;

        // Mouse wheel for zoom
        svg.addEventListener('wheel', function (e) {{
            e.preventDefault();
            const scaleFactor = 1.1;
            const mouseX = e.offsetX;
            const mouseY = e.offsetY;
            const [x, y, w, h] = viewBox;

            const zoom = e.deltaY < 0 ? 1 / scaleFactor : scaleFactor;
            const newW = w * zoom;
            const newH = h * zoom;

            // Keep the mouse position stable
            const dx = (mouseX / svg.clientWidth) * (w - newW);
            const dy = (mouseY / svg.clientHeight) * (h - newH);

            viewBox = [x + dx, y + dy, newW, newH];
            svg.setAttribute('viewBox', viewBox.join(' '));
        }});

        // Mouse down to start panning
        svg.addEventListener('mousedown', function (e) {{
            isPanning = true;
            startX = e.clientX;
            startY = e.clientY;
        }});

        // Mouse move to pan
        svg.addEventListener('mousemove', function (e) {{
            if (!isPanning) return;
            const dx = (e.clientX - startX) * (viewBox[2] / svg.clientWidth);
            const dy = (e.clientY - startY) * (viewBox[3] / svg.clientHeight);
            viewBox[0] -= dx;
            viewBox[1] -= dy;
            svg.setAttribute('viewBox', viewBox.join(' '));
            startX = e.clientX;
            startY = e.clientY;
        }});

        // Mouse up to stop panning
        window.addEventListener('mouseup', function () {{
            isPanning = false;
        }});
    </script>
</body>
</html>";

                    // Insert the raw SVG markup into the HTML template
                    string htmlContent = string.Format(htmlTemplate, svgContent);

                    string htmlFilePath = Path.Combine(Environment.CurrentDirectory, "chart.html");
                    File.WriteAllText(htmlFilePath, htmlContent, Encoding.UTF8);
                    Console.WriteLine($"HTML page with interactive SVG saved to: {htmlFilePath}");
                }

                Console.WriteLine("Process completed successfully. Open chart.html in a browser to view the interactive chart.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
