using System;
using System.IO;
using System.Xml;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

class Program
{
    static void Main(string[] args)
    {
        // Path to the input workbook (change as needed)
        const string workbookPath = "input.xlsx";

        // Desired SVG dimensions (in pixels)
        const int desiredWidth = 800;
        const int desiredHeight = 600;

        // Load the workbook (create a new one if the file does not exist)
        Workbook workbook;
        try
        {
            if (File.Exists(workbookPath))
            {
                workbook = new Workbook(workbookPath);
            }
            else
            {
                Console.WriteLine($"File \"{workbookPath}\" not found. Creating a new workbook.");
                workbook = new Workbook();
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook \"{workbookPath}\": {ex.Message}");
            return;
        }

        // Get the first worksheet
        Worksheet sheet = workbook.Worksheets[0];

        // Ensure there is at least one chart; if not, create a simple column chart
        Chart chart;
        if (sheet.Charts.Count == 0)
        {
            // Populate some sample data
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["A4"].PutValue("C");
            sheet.Cells["B4"].PutValue(30);

            // Add a column chart
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
            chart = sheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";
        }
        else
        {
            chart = sheet.Charts[0];
        }

        // Configure SVG rendering options
        ImageOrPrintOptions options = new ImageOrPrintOptions
        {
            ImageType = Aspose.Cells.Drawing.ImageType.Svg,
            OnePagePerSheet = true,
            // Obsolete property; retained for compatibility
            SVGFitToViewPort = false
        };

        // Set the desired output size (this influences the viewBox width/height)
        options.SetDesiredSize(desiredWidth, desiredHeight, false);

        // Render the chart to an in‑memory SVG
        string svgContent;
        using (MemoryStream svgStream = new MemoryStream())
        {
            try
            {
                chart.ToImage(svgStream, options);
                svgStream.Position = 0;
                using (StreamReader reader = new StreamReader(svgStream))
                {
                    svgContent = reader.ReadToEnd();
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to render chart to SVG: {ex.Message}");
                return;
            }
        }

        // Parse the viewBox attribute from the generated SVG
        string viewBox = null;
        try
        {
            XmlDocument doc = new XmlDocument();
            doc.LoadXml(svgContent);
            XmlElement root = doc.DocumentElement; // <svg ...>
            viewBox = root?.GetAttribute("viewBox");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to parse SVG XML: {ex.Message}");
            return;
        }

        if (string.IsNullOrEmpty(viewBox))
        {
            Console.WriteLine("The generated SVG does not contain a viewBox attribute.");
            return;
        }

        // viewBox format: "minX minY width height"
        string[] parts = viewBox.Split(new[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length != 4 ||
            !float.TryParse(parts[2], out float viewBoxWidth) ||
            !float.TryParse(parts[3], out float viewBoxHeight))
        {
            Console.WriteLine($"Unexpected viewBox format: \"{viewBox}\"");
            return;
        }

        // Compare the viewBox dimensions with the desired size
        bool widthMatches = Math.Abs(viewBoxWidth - desiredWidth) < 0.1f;
        bool heightMatches = Math.Abs(viewBoxHeight - desiredHeight) < 0.1f;

        Console.WriteLine("=== SVG ViewBox Validation ===");
        Console.WriteLine($"Desired size   : {desiredWidth} x {desiredHeight} pixels");
        Console.WriteLine($"ViewBox values : {viewBoxWidth} x {viewBoxHeight} pixels");
        Console.WriteLine($"Width match    : {widthMatches}");
        Console.WriteLine($"Height match   : {heightMatches}");

        if (widthMatches && heightMatches)
        {
            Console.WriteLine("Result: The SVG viewBox dimensions match the original worksheet (chart) size.");
        }
        else
        {
            Console.WriteLine("Result: Mismatch detected between SVG viewBox and the expected size.");
        }

        // Optionally, write the SVG to a file for visual inspection
        const string outputSvgPath = "output_chart.svg";
        try
        {
            File.WriteAllText(outputSvgPath, svgContent);
            Console.WriteLine($"SVG file saved to \"{outputSvgPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to write SVG file: {ex.Message}");
        }
    }
}