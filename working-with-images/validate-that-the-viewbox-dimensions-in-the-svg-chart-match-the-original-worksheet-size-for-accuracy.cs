using System;
using System.IO;
using System.Text.RegularExpressions;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Charts;

class Program
{
    // Tolerance for floating point comparison (in pixels)
    private const double Tolerance = 0.5;

    static void Main(string[] args)
    {
        try
        {
            // Determine input workbook and output SVG paths
            string workbookPath;
            string svgPath;

            if (args.Length >= 2)
            {
                workbookPath = args[0];
                svgPath = args[1];
            }
            else
            {
                // If not enough arguments, create a temporary workbook with a chart
                workbookPath = Path.Combine(Path.GetTempPath(), "SampleChart.xlsx");
                svgPath = Path.Combine(Path.GetTempPath(), "SampleChart.svg");
                CreateSampleWorkbookWithChart(workbookPath);
                Console.WriteLine($"Created sample workbook at: {workbookPath}");
            }

            // Ensure the workbook file exists before loading
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Workbook file not found: {workbookPath}");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(workbookPath);
            Worksheet sheet = workbook.Worksheets[0];

            // Ensure there is at least one chart
            if (sheet.Charts.Count == 0)
            {
                Console.WriteLine("No charts found in the first worksheet.");
                return;
            }

            // Get the first chart
            Chart chart = sheet.Charts[0];

            // Render the chart to SVG using SvgImageOptions
            SvgImageOptions svgOptions = new SvgImageOptions
            {
                // We want the viewBox to reflect the actual size, not to be stretched
                FitToViewPort = false
            };

            // Ensure the directory for the SVG file exists
            string? svgDir = Path.GetDirectoryName(svgPath);
            if (!string.IsNullOrEmpty(svgDir) && !Directory.Exists(svgDir))
                Directory.CreateDirectory(svgDir);

            // Save SVG to file
            chart.ToImage(svgPath, svgOptions);
            Console.WriteLine($"Chart rendered to SVG: {svgPath}");

            // Read SVG content
            string svgContent = File.ReadAllText(svgPath);

            // Extract viewBox attribute using regex
            // viewBox="minX minY width height"
            var viewBoxMatch = Regex.Match(svgContent,
                @"viewBox\s*=\s*""\s*([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)\s+([\d\.]+)\s*""");
            if (!viewBoxMatch.Success)
            {
                Console.WriteLine("Unable to locate viewBox attribute in the SVG content.");
                return;
            }

            double viewBoxMinX = double.Parse(viewBoxMatch.Groups[1].Value);
            double viewBoxMinY = double.Parse(viewBoxMatch.Groups[2].Value);
            double viewBoxWidth = double.Parse(viewBoxMatch.Groups[3].Value);
            double viewBoxHeight = double.Parse(viewBoxMatch.Groups[4].Value);

            Console.WriteLine(
                $"Extracted viewBox: minX={viewBoxMinX}, minY={viewBoxMinY}, width={viewBoxWidth}, height={viewBoxHeight}");

            // Obtain chart dimensions in points (Aspose.Cells uses points)
            // Convert points to pixels (1 point = 96/72 pixels)
            const double pointsToPixels = 96.0 / 72.0;
            double chartWidthPx = 0;
            double chartHeightPx = 0;

            // Use reflection to get Width/Height (covers different API versions)
            Type chartType = chart.GetType();
            PropertyInfo? widthProp = chartType.GetProperty("Width");
            PropertyInfo? heightProp = chartType.GetProperty("Height");

            if (widthProp != null && heightProp != null)
            {
                double widthPoints = Convert.ToDouble(widthProp.GetValue(chart));
                double heightPoints = Convert.ToDouble(heightProp.GetValue(chart));
                chartWidthPx = widthPoints * pointsToPixels;
                chartHeightPx = heightPoints * pointsToPixels;
            }
            else
            {
                // Fallback: try to obtain ChartObject which holds size information
                PropertyInfo? chartObjProp = chartType.GetProperty("ChartObject");
                if (chartObjProp != null)
                {
                    object? chartObj = chartObjProp.GetValue(chart);
                    if (chartObj != null)
                    {
                        PropertyInfo? wProp = chartObj.GetType().GetProperty("Width");
                        PropertyInfo? hProp = chartObj.GetType().GetProperty("Height");
                        if (wProp != null && hProp != null)
                        {
                            double widthPoints = Convert.ToDouble(wProp.GetValue(chartObj));
                            double heightPoints = Convert.ToDouble(hProp.GetValue(chartObj));
                            chartWidthPx = widthPoints * pointsToPixels;
                            chartHeightPx = heightPoints * pointsToPixels;
                        }
                    }
                }
            }

            if (chartWidthPx == 0 && chartHeightPx == 0)
            {
                Console.WriteLine("Unable to determine chart dimensions.");
                return;
            }

            Console.WriteLine($"Chart dimensions (pixels): width={chartWidthPx:F2}, height={chartHeightPx:F2}");

            // Compare viewBox dimensions with chart dimensions
            bool widthMatches = Math.Abs(viewBoxWidth - chartWidthPx) <= Tolerance;
            bool heightMatches = Math.Abs(viewBoxHeight - chartHeightPx) <= Tolerance;

            if (widthMatches && heightMatches)
            {
                Console.WriteLine("SUCCESS: viewBox dimensions match the original chart size.");
            }
            else
            {
                Console.WriteLine("FAILURE: viewBox dimensions do NOT match the original chart size.");
                if (!widthMatches)
                    Console.WriteLine($"  Width mismatch: viewBox={viewBoxWidth} vs chart={chartWidthPx:F2}");
                if (!heightMatches)
                    Console.WriteLine($"  Height mismatch: viewBox={viewBoxHeight} vs chart={chartHeightPx:F2}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    /// <summary>
    /// Creates a simple workbook with sample data and a column chart.
    /// The workbook is saved to the specified path.
    /// </summary>
    private static void CreateSampleWorkbookWithChart(string filePath)
    {
        try
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["A2"].PutValue("A");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["A3"].PutValue("B");
            ws.Cells["B3"].PutValue(20);
            ws.Cells["A4"].PutValue("C");
            ws.Cells["B4"].PutValue(30);

            // Add a column chart
            int chartIndex = ws.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = ws.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Optionally set explicit size (in points)
            // Use reflection to set size if properties are unavailable
            Type chartType = chart.GetType();
            PropertyInfo? widthProp = chartType.GetProperty("Width");
            PropertyInfo? heightProp = chartType.GetProperty("Height");
            if (widthProp != null && heightProp != null)
            {
                widthProp.SetValue(chart, 400.0);
                heightProp.SetValue(chart, 300.0);
            }
            else
            {
                // Fallback to ChartObject if present
                PropertyInfo? chartObjProp = chartType.GetProperty("ChartObject");
                if (chartObjProp != null)
                {
                    object? chartObj = chartObjProp.GetValue(chart);
                    if (chartObj != null)
                    {
                        PropertyInfo? wProp = chartObj.GetType().GetProperty("Width");
                        PropertyInfo? hProp = chartObj.GetType().GetProperty("Height");
                        if (wProp != null && hProp != null)
                        {
                            wProp.SetValue(chartObj, 400.0);
                            hProp.SetValue(chartObj, 300.0);
                        }
                    }
                }
            }

            // Ensure the directory exists
            string? dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);

            wb.Save(filePath, SaveFormat.Xlsx);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
        }
    }
}