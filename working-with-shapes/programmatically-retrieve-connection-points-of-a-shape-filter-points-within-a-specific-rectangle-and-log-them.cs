// Title: Retrieve shape connection points and filter them within a specific rectangle using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells example to get shape connection points and keep those inside a rectangle | how to use GetConnectionPoints method to filter auto shape points by bounds in Aspose.Cells | filtering shape connection points within pixel coordinates using Aspose.Cells .NET | Aspose.Cells retrieve and log connection points of a rectangle shape in C# | select shape connection points that lie inside a defined area with Aspose.Cells
// Tags: Aspose.Cells GetConnectionPoints API | auto shape connection points extraction C# | filter shape points by rectangle bounds Aspose.Cells | shape coordinate filtering Aspose.Cells .NET | retrieve and log shape connection points Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeConnectionPointsDemo
{
    // The sample loads (or creates) an Excel workbook, finds the first auto‑shape, calls GetConnectionPoints to obtain all X/Y coordinate pairs, filters those that fall inside a user‑defined rectangle (0‑200 pixels), and writes the qualifying points to the console.
    class Program
    {
        // Define the rectangle within which we want to keep connection points.
        // The rectangle is defined in the same coordinate system as the shape's connection points.
        // X: horizontal (pixels), Y: vertical (pixels)
        private const float RectLeft = 0f;
        private const float RectTop = 0f;
        private const float RectRight = 200f;
        private const float RectBottom = 200f;

        static void Main(string[] args)
        {
            try
            {
                // Path to the workbook. Change this path as needed.
                string workbookPath = "input.xlsx";

                Workbook workbook;
                Worksheet worksheet;

                if (File.Exists(workbookPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(workbookPath);
                    worksheet = workbook.Worksheets[0];
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                else
                {
                    // Create a new workbook and add a shape so we have something to work with.
                    workbook = new Workbook();
                    worksheet = workbook.Worksheets[0];
                    Console.WriteLine("Input workbook not found. Created a new workbook with a sample shape.");

                    // Add a rectangle shape (you can change the type or dimensions as needed)
                    // Parameters: upper left row, top offset (pixels), upper left column, left offset (pixels), height (pixels), width (pixels)
                    Shape shape = worksheet.Shapes.AddRectangle(1, 0, 1, 0, 100, 200);
                    shape.Name = "SampleRectangle";

                    // Save the workbook so the user can see the generated file (optional)
                    workbook.Save("generated_input.xlsx");
                    Console.WriteLine("Generated workbook saved as \"generated_input.xlsx\".");
                }

                // Find the first shape in the worksheet (or you could locate by name)
                Shape targetShape = null;
                foreach (Shape s in worksheet.Shapes)
                {
                    // Skip shapes that are not auto shapes (connection points are defined for auto shapes)
                    if (s.AutoShapeType != AutoShapeType.Unknown)
                    {
                        targetShape = s;
                        break;
                    }
                }

                if (targetShape == null)
                {
                    Console.WriteLine("No suitable shape with connection points found in the worksheet.");
                    return;
                }

                Console.WriteLine($"Processing shape \"{targetShape.Name}\" (AutoShapeType: {targetShape.AutoShapeType}).");

                // Retrieve all connection points of the shape.
                // GetConnectionPoints returns an array of float[2] where [0] = X, [1] = Y.
                float[][] connectionPoints = targetShape.GetConnectionPoints();

                if (connectionPoints == null || connectionPoints.Length == 0)
                {
                    Console.WriteLine("The shape does not expose any connection points.");
                    return;
                }

                Console.WriteLine($"Total connection points retrieved: {connectionPoints.Length}");

                // Filter points that lie within the defined rectangle.
                Console.WriteLine($"Filtering points inside rectangle: Left={RectLeft}, Top={RectTop}, Right={RectRight}, Bottom={RectBottom}");
                int filteredCount = 0;
                for (int i = 0; i < connectionPoints.Length; i++)
                {
                    float x = connectionPoints[i][0];
                    float y = connectionPoints[i][1];

                    bool inside = x >= RectLeft && x <= RectRight && y >= RectTop && y <= RectBottom;
                    if (inside)
                    {
                        filteredCount++;
                        Console.WriteLine($"Point {i + 1}: X={x}, Y={y}  <-- Inside");
                    }
                    else
                    {
                        Console.WriteLine($"Point {i + 1}: X={x}, Y={y}");
                    }
                }

                Console.WriteLine($"Points inside rectangle: {filteredCount}");
            }
            catch (Exception ex)
            {
                // Log any unexpected errors.
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
