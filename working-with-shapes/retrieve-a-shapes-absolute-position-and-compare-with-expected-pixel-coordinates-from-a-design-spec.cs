// Title: Check Excel shape pixel position against a JSON design specification using Aspose.Cells for .NET
// Common Searches: how to read a shape's LeftToCorner and TopToCorner values with Aspose.Cells in C# | compare Excel shape coordinates with values from a JSON file using Aspose.Cells | verify Excel drawing object placement matches design spec in .NET | retrieve absolute pixel location of a shape in an XLSX workbook with Aspose.Cells | C# code to validate shape placement against expected pixel offsets
// Tags: Aspose.Cells retrieve shape pixel coordinates | C# get shape LeftToCorner property | Excel shape position validation with JSON spec | Aspose.Cells compare shape location to design values | verify shape placement in XLSX using Aspose.Cells

using System;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePositionVerifier
{
    // Model for design specification JSON
    // The example reads a JSON design specification that defines a shape name and its expected left/top pixel offsets, opens (or creates) an Excel workbook, locates the shape by name on the first worksheet, obtains its absolute pixel coordinates via the LeftToCorner and TopToCorner properties, and compares them with the expected values, reporting whether the shape position matches the design spec and optionally correcting it.
    public class ShapeSpec
    {
        public string ShapeName { get; set; }
        public int ExpectedLeft { get; set; }   // pixels from worksheet left border
        public int ExpectedTop { get; set; }    // pixels from worksheet top border
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            const string workbookPath = "input.xlsx";
            const string specPath = "designSpec.json";

            // Ensure the design spec exists
            if (!File.Exists(specPath))
            {
                Console.WriteLine($"Design spec file not found: {specPath}");
                Console.WriteLine("Creating a sample spec file for demonstration purposes.");
                var sampleSpec = new ShapeSpec
                {
                    ShapeName = "DemoRectangle",
                    ExpectedLeft = 50,
                    ExpectedTop = 30
                };
                File.WriteAllText(specPath, JsonSerializer.Serialize(sampleSpec, new JsonSerializerOptions { WriteIndented = true }));
                Console.WriteLine($"Sample spec written to {specPath}. Please edit it to match your design and re‑run.");
                return;
            }

            // Load design specification
            ShapeSpec spec;
            try
            {
                string json = File.ReadAllText(specPath);
                spec = JsonSerializer.Deserialize<ShapeSpec>(json);
                if (spec == null || string.IsNullOrWhiteSpace(spec.ShapeName))
                {
                    Console.WriteLine("Design spec is invalid or missing required fields.");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read or parse design spec: {ex.Message}");
                return;
            }

            // Load or create workbook
            Workbook workbook;
            if (File.Exists(workbookPath))
            {
                try
                {
                    workbook = new Workbook(workbookPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to open workbook '{workbookPath}': {ex.Message}");
                    return;
                }
            }
            else
            {
                Console.WriteLine($"Workbook not found at '{workbookPath}'. Creating a new workbook with a sample shape.");
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                // Add a rectangle shape with known position (matches sample spec)
                Shape rect = ws.Shapes.AddRectangle(1, spec.ExpectedTop, spec.ExpectedLeft, 100, 80, 0);
                rect.Name = spec.ShapeName;
                // Save the workbook for future runs
                workbook.Save(workbookPath);
                Console.WriteLine($"Sample workbook saved as '{workbookPath}'. Re‑run the program to verify the shape position.");
                return;
            }

            // Retrieve the first worksheet (or you could search all worksheets)
            Worksheet worksheet = workbook.Worksheets[0];

            // Find the shape by name
            Shape targetShape = null;
            foreach (Shape shape in worksheet.Shapes)
            {
                if (shape.Name.Equals(spec.ShapeName, StringComparison.OrdinalIgnoreCase))
                {
                    targetShape = shape;
                    break;
                }
            }

            if (targetShape == null)
            {
                Console.WriteLine($"Shape named '{spec.ShapeName}' was not found in worksheet '{worksheet.Name}'.");
                Console.WriteLine("Available shapes:");
                foreach (Shape shape in worksheet.Shapes)
                {
                    Console.WriteLine($" - {shape.Name}");
                }
                return;
            }

            // Retrieve absolute position (pixel offsets from worksheet borders)
            int actualLeft = targetShape.LeftToCorner;   // horizontal offset in pixels
            int actualTop = targetShape.TopToCorner;    // vertical offset in pixels

            Console.WriteLine($"Shape '{targetShape.Name}' position:");
            Console.WriteLine($"  LeftToCorner (actual) = {actualLeft} px");
            Console.WriteLine($"  TopToCorner  (actual) = {actualTop} px");
            Console.WriteLine($"  Expected Left = {spec.ExpectedLeft} px");
            Console.WriteLine($"  Expected Top  = {spec.ExpectedTop} px");

            // Compare with expected values
            bool leftMatches = actualLeft == spec.ExpectedLeft;
            bool topMatches = actualTop == spec.ExpectedTop;

            if (leftMatches && topMatches)
            {
                Console.WriteLine("✅ Shape position matches the design specification.");
            }
            else
            {
                Console.WriteLine("❌ Shape position does NOT match the design specification.");
                if (!leftMatches)
                {
                    Console.WriteLine($"   • Left offset mismatch: expected {spec.ExpectedLeft}, actual {actualLeft} (difference {actualLeft - spec.ExpectedLeft} px)");
                }
                if (!topMatches)
                {
                    Console.WriteLine($"   • Top offset mismatch: expected {spec.ExpectedTop}, actual {actualTop} (difference {actualTop - spec.ExpectedTop} px)");
                }
            }

            // Optionally, you could update the shape to meet the spec
            // Uncomment the following lines if you want the program to auto‑correct:
            /*
            if (!leftMatches) targetShape.LeftToCorner = spec.ExpectedLeft;
            if (!topMatches)  targetShape.TopToCorner = spec.ExpectedTop;
            workbook.Save(workbookPath);
            Console.WriteLine("Shape position corrected and workbook saved.");
            */
        }
    }
}
