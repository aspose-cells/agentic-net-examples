using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsSvgTooltip
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a workbook and populate some data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(0.80);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(2.50);

                // 2. Prepare SVG rendering options
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg, // correct enum reference
                    OnePagePerSheet = true,
                    // Optional: give a CSS prefix to avoid clashes (obsolete but still functional)
                    SvgCssPrefix = "aspose_"
                };

                // 3. Render the first worksheet to SVG in a memory stream
                SheetRender renderer = new SheetRender(sheet, options);
                using (MemoryStream svgStream = new MemoryStream())
                {
                    renderer.ToImage(0, svgStream);
                    svgStream.Position = 0;

                    // 4. Read the SVG content as text
                    string svgContent;
                    using (StreamReader reader = new StreamReader(svgStream))
                    {
                        svgContent = reader.ReadToEnd();
                    }

                    // 5. JavaScript that adds simple tooltips on hover
                    string script = @"
    <script type=""text/ecmascript""><![CDATA[
        function addTooltips() {
            var rects = document.getElementsByTagName('rect');
            for (var i = 0; i < rects.length; i++) {
                (function(rect) {
                    var title = document.createElementNS('http://www.w3.org/2000/svg', 'title');
                    rect.appendChild(title);
                    rect.addEventListener('mouseover', function(evt) {
                        var siblingTexts = rect.parentNode.getElementsByTagName('text');
                        var cellText = '';
                        for (var j = 0; j < siblingTexts.length; j++) {
                            var textNode = siblingTexts[j];
                            if (textNode.getAttribute('y') === rect.getAttribute('y')) {
                                cellText = textNode.textContent;
                                break;
                            }
                        }
                        title.textContent = 'Value: ' + cellText;
                    });
                    rect.addEventListener('mouseout', function(evt) {
                        title.textContent = '';
                    });
                })(rects[i]);
            }
        }
        if (document.readyState === 'complete') {
            addTooltips();
        } else {
            window.addEventListener('load', addTooltips);
        }
    ]]></script>";

                    // 6. Insert the script right after the opening <svg> tag
                    int svgTagEnd = svgContent.IndexOf('>');
                    if (svgTagEnd > -1)
                    {
                        svgContent = svgContent.Insert(svgTagEnd + 1, script);
                    }
                    else
                    {
                        Console.WriteLine("Failed to locate the <svg> tag in the generated content.");
                    }

                    // 7. Write the modified SVG to a file
                    string outputPath = "WorkbookWithTooltips.svg";
                    File.WriteAllText(outputPath, svgContent, Encoding.UTF8);
                    Console.WriteLine($"SVG file with embedded JavaScript saved to: {Path.GetFullPath(outputPath)}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}