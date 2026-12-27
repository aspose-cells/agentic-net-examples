// Title: C# example: read an Excel shape’s connection points with Aspose.Cells, compute its bounding box, and write width/height to worksheet cells
// Common Searches: Aspose.Cells C# get shape connection points and calculate shape dimensions | How to compute the bounding box of an Excel shape using Aspose.Cells .NET | Write shape width and height values to worksheet cells with Aspose.Cells API | Retrieve shape connection points and export min/max coordinates in C# | Calculate shape size from connection points in an Excel file using Aspose.Cells
// Tags: Aspose.Cells GetConnectionPoints method | compute shape bounding box in Excel using C# | export shape width height to worksheet cells | C# read shape connection points Aspose.Cells | Excel shape size measurement Aspose.Cells API

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The sample loads an existing workbook or creates a new one with a rectangle shape, uses the GetConnectionPoints() method to obtain the shape's connection points, calculates the minimum and maximum X/Y values to derive the shape's width and height, writes the shape name, dimensions, and extreme coordinates into cells A1‑B7, and saves the result to an output XLSX file.
class Program
{
    static void Main(string[] args)
    {
        // Paths for input and output workbooks.
        // If the input file does not exist, a new workbook with a sample shape will be created.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        Workbook workbook;

        // Load existing workbook or create a new one with a rectangle shape.
        if (System.IO.File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from '{inputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }
        }
        else
        {
            workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];

            // Add a rectangle shape to ensure there is at least one shape with connection points.
            // Parameters: upper left row, upper left column, top offset (pixels), left offset (pixels), height (pixels), width (pixels)
            Shape rect = ws.Shapes.AddRectangle(2, 1, 0, 0, 100, 200);
            rect.Name = "SampleRectangle";
            Console.WriteLine("Created a new workbook with a sample rectangle shape.");
        }

        Worksheet worksheet = workbook.Worksheets[0];

        // Ensure there is at least one shape in the worksheet.
        if (worksheet.Shapes.Count == 0)
        {
            Console.WriteLine("No shapes found in the worksheet. Exiting.");
            return;
        }

        // Use the first shape for demonstration.
        Shape shape = worksheet.Shapes[0];
        Console.WriteLine($"Processing shape: Name='{shape.Name}', Type='{shape.AutoShapeType}'.");

        // Retrieve connection points.
        float[][] connectionPoints = shape.GetConnectionPoints();

        if (connectionPoints == null || connectionPoints.Length == 0)
        {
            Console.WriteLine("The selected shape does not contain any connection points.");
            return;
        }

        // Calculate the bounding box based on connection points.
        float minX = float.MaxValue;
        float maxX = float.MinValue;
        float minY = float.MaxValue;
        float maxY = float.MinValue;

        foreach (float[] point in connectionPoints)
        {
            if (point == null || point.Length < 2)
                continue; // Skip malformed entries.

            float x = point[0];
            float y = point[1];

            if (x < minX) minX = x;
            if (x > maxX) maxX = x;
            if (y < minY) minY = y;
            if (y > maxY) maxY = y;
        }

        float width = maxX - minX;
        float height = maxY - minY;

        // Write the calculated dimensions and raw extremes to worksheet cells.
        Cells cells = worksheet.Cells;
        cells["A1"].PutValue("Shape Name");
        cells["B1"].PutValue(shape.Name);
        cells["A2"].PutValue("Width (pixels)");
        cells["B2"].PutValue(width);
        cells["A3"].PutValue("Height (pixels)");
        cells["B3"].PutValue(height);
        cells["A4"].PutValue("Min X");
        cells["B4"].PutValue(minX);
        cells["A5"].PutValue("Max X");
        cells["B5"].PutValue(maxX);
        cells["A6"].PutValue("Min Y");
        cells["B6"].PutValue(minY);
        cells["A7"].PutValue("Max Y");
        cells["B7"].PutValue(maxY);

        // Save the workbook with the results.
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Successfully saved results to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
