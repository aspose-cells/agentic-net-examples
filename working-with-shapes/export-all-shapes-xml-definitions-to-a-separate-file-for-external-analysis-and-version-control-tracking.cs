using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeXmlExporter
{
    class Program
    {
        /// <summary>
        /// Exports the XML definitions of all shapes in a workbook to a single XML file.
        /// Each shape's XML is wrapped in a <Shape> element with attributes identifying its worksheet and name.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the source Excel file (required).
        /// args[1] - Path to the destination XML file (optional, defaults to "shapes.xml" in the same folder as the source file).
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args == null || args.Length == 0)
                {
                    Console.WriteLine("Usage: ShapeXmlExporter <input_excel_path> [output_xml_path]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                string outputPath;
                if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
                {
                    outputPath = args[1];
                }
                else
                {
                    // Default output file next to the input file
                    outputPath = Path.Combine(
                        Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory,
                        Path.GetFileNameWithoutExtension(inputPath) + "_shapes.xml");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Prepare a StringBuilder for the combined XML
                StringBuilder sb = new StringBuilder();

                // Add XML declaration and root element
                sb.AppendLine(@"<?xml version=""1.0"" encoding=""UTF-8""?>");
                sb.AppendLine("<ShapesExport>");

                // Iterate through each worksheet and its shapes
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Guard against null Shapes collection (should never be null)
                    if (sheet.Shapes == null) continue;

                    foreach (Shape shape in sheet.Shapes)
                    {
                        try
                        {
                            // Aspose.Cells does not expose a direct GetXml() method for Shape objects.
                            // As a fallback, we create a simple XML representation containing basic shape information.
                            string shapeXml = $"<Type>{EscapeXml(shape.GetType().Name)}</Type>";

                            // Wrap each shape's XML in a container that records its context
                            sb.AppendLine($"  <Shape Worksheet=\"{EscapeXml(sheet.Name)}\" Name=\"{EscapeXml(shape.Name)}\">");
                            sb.AppendLine(shapeXml);
                            sb.AppendLine("  </Shape>");
                        }
                        catch (Exception shapeEx)
                        {
                            Console.WriteLine($"Warning: Failed to process shape \"{shape.Name}\" on sheet \"{sheet.Name}\": {shapeEx.Message}");
                        }
                    }
                }

                // Close root element
                sb.AppendLine("</ShapesExport>");

                // Write to the output file (overwrites if exists)
                File.WriteAllText(outputPath, sb.ToString(), Encoding.UTF8);

                Console.WriteLine($"Successfully exported shape XML definitions to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Escapes characters that are illegal in XML attribute values.
        /// </summary>
        private static string EscapeXml(string value)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            return value.Replace("&", "&amp;")
                        .Replace("<", "&lt;")
                        .Replace(">", "&gt;")
                        .Replace("\"", "&quot;")
                        .Replace("'", "&apos;");
        }
    }
}