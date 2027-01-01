using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeGeometryImportDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the demo.
        /// The program loads a custom shape geometry definition from an XML file
        /// and applies it to an existing shape in a workbook.
        /// </summary>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Determine the XML file path (default if no argument supplied)
            // -----------------------------------------------------------------
            string xmlFilePath = args.Length > 0 ? args[0] : "shapeGeometry.xml";

            if (!File.Exists(xmlFilePath))
            {
                Console.WriteLine($"Error: Geometry XML file not found at '{Path.GetFullPath(xmlFilePath)}'.");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Read the XML content that describes the custom geometry
            // -----------------------------------------------------------------
            string geometryXml;
            try
            {
                geometryXml = File.ReadAllText(xmlFilePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading XML file: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Create a new workbook and add a placeholder rectangle shape
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            Shape baseShape = worksheet.Shapes.AddAutoShape(
                AutoShapeType.Rectangle, // placeholder type – will be replaced by custom geometry
                2,   // row index (zero‑based)
                2,   // column index (zero‑based)
                0,   // upper left offset X (pixels)
                0,   // upper left offset Y (pixels)
                200, // width in pixels
                100  // height in pixels
            );

            baseShape.Name = "CustomGeometryShape";

            // -----------------------------------------------------------------
            // 4. Apply the custom geometry (using dynamic to support multiple versions)
            // -----------------------------------------------------------------
            try
            {
                // Some Aspose.Cells versions expose a CustomGeometry property; use dynamic to avoid compile‑time errors
                dynamic dynShape = baseShape;
                dynShape.CustomGeometry.LoadFromXml(geometryXml);
                Console.WriteLine("Custom geometry loaded successfully from XML.");
            }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
            {
                Console.WriteLine("CustomGeometry property is not available in this Aspose.Cells version. Skipping custom geometry import.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error applying custom geometry: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 5. (Optional) Adjust shape adjust values if the XML defines any
            // -----------------------------------------------------------------
            try
            {
                Geometry geometry = baseShape.Geometry;
                if (geometry != null && geometry.ShapeAdjustValues != null && geometry.ShapeAdjustValues.Count > 0)
                {
                    geometry.ShapeAdjustValues[0].Value = 0.5;
                    Console.WriteLine("Adjusted first shape guide value to 0.5.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Warning: Unable to modify shape adjust values – {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 6. Save the workbook
            // -----------------------------------------------------------------
            string outputPath = "ShapeWithCustomGeometry.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}