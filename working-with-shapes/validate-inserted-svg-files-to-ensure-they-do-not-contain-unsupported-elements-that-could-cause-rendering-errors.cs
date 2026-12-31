using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SvgValidator
{
    class Program
    {
        // List of SVG element names that are known to be unsupported by Aspose.Cells rendering engine.
        private static readonly HashSet<string> UnsupportedSvgElements = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "script",
            "foreignObject",
            "iframe",
            "embed",
            "object",
            "audio",
            "video",
            "canvas",
            "filter",
            "animate",
            "animateMotion",
            "animateTransform",
            "set",
            "metadata"
        };

        static void Main(string[] args)
        {
            try
            {
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: SvgValidator <excel-file-path> [license-file-path]");
                    return;
                }

                string excelPath = args[0];
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                    return;
                }

                // Optional license loading
                if (args.Length > 1)
                {
                    string licensePath = args[1];
                    if (File.Exists(licensePath))
                    {
                        try
                        {
                            var license = new Aspose.Cells.License();
                            license.SetLicense(licensePath);
                            Console.WriteLine("Aspose.Cells license loaded successfully.");
                        }
                        catch (Exception licEx)
                        {
                            Console.WriteLine($"Warning: Failed to load license. {licEx.Message}");
                        }
                    }
                    else
                    {
                        Console.WriteLine($"Warning: License file not found at '{licensePath}'. Running in evaluation mode.");
                    }
                }

                // Load workbook with safety check
                Workbook workbook;
                try
                {
                    workbook = new Workbook(excelPath);
                    Console.WriteLine($"Workbook loaded. Worksheets count: {workbook.Worksheets.Count}");
                }
                catch (Exception wbEx)
                {
                    Console.WriteLine($"Error loading workbook: {wbEx.Message}");
                    return;
                }

                bool anySvgFound = false;
                bool anyUnsupportedFound = false;

                for (int wsIndex = 0; wsIndex < workbook.Worksheets.Count; wsIndex++)
                {
                    Worksheet sheet = workbook.Worksheets[wsIndex];
                    Console.WriteLine($"\nProcessing Worksheet [{wsIndex}] \"{sheet.Name}\"");

                    // Process pictures (including inserted SVG images)
                    foreach (Picture pic in sheet.Pictures)
                    {
                        try
                        {
                            // Try to obtain the image format via reflection (covers different library versions)
                            var picType = pic.GetType();
                            var formatProp = picType.GetProperty("ImageFormatType");
                            var formatValue = formatProp?.GetValue(pic);
                            bool isSvg = formatValue != null &&
                                         formatValue.ToString().Equals("Svg", StringComparison.OrdinalIgnoreCase);

                            // Fallback: inspect the first few bytes of the image data for an SVG header
                            if (!isSvg)
                            {
                                var bytesProp = picType.GetProperty("ImageBytes");
                                var bytes = bytesProp?.GetValue(pic) as byte[];
                                if (bytes != null && bytes.Length > 0)
                                {
                                    string header = Encoding.UTF8.GetString(bytes, 0, Math.Min(100, bytes.Length));
                                    isSvg = header.TrimStart().StartsWith("<svg", StringComparison.OrdinalIgnoreCase);
                                }
                            }

                            if (!isSvg)
                                continue; // Not an SVG picture

                            anySvgFound = true;
                            Console.WriteLine($"  Found SVG picture at position ({pic.Left}, {pic.Top}) with size ({pic.Width}x{pic.Height})");

                            // Retrieve image bytes (again via reflection)
                            var imgBytesProp = picType.GetProperty("ImageBytes");
                            var imgBytes = imgBytesProp?.GetValue(pic) as byte[];
                            if (imgBytes == null || imgBytes.Length == 0)
                            {
                                Console.WriteLine("    Warning: SVG picture has no image data.");
                                continue;
                            }

                            string svgContent = Encoding.UTF8.GetString(imgBytes);
                            List<string> unsupported = ValidateSvg(svgContent);

                            if (unsupported.Count == 0)
                            {
                                Console.WriteLine("    Validation passed: No unsupported elements detected.");
                            }
                            else
                            {
                                anyUnsupportedFound = true;
                                Console.WriteLine("    Validation failed: Unsupported SVG elements detected:");
                                foreach (string elem in unsupported.Distinct())
                                {
                                    Console.WriteLine($"      - <{elem}>");
                                }

                                // Optionally, write the problematic SVG to a file for inspection
                                string guidPart = Guid.NewGuid().ToString("N").Substring(0, 8);
                                string safeSheetName = string.Concat(sheet.Name.Split(Path.GetInvalidFileNameChars()));
                                string outFileName = $"InvalidSvg_{safeSheetName}_{guidPart}.svg";
                                try
                                {
                                    File.WriteAllText(outFileName, svgContent, Encoding.UTF8);
                                    Console.WriteLine($"    Problematic SVG saved to: {outFileName}");
                                }
                                catch (Exception writeEx)
                                {
                                    Console.WriteLine($"    Error saving SVG file: {writeEx.Message}");
                                }
                            }
                        }
                        catch (Exception picEx)
                        {
                            Console.WriteLine($"    Error processing picture: {picEx.Message}");
                        }
                    }
                }

                if (!anySvgFound)
                {
                    Console.WriteLine("\nNo SVG images were found in the workbook.");
                }
                else if (!anyUnsupportedFound)
                {
                    Console.WriteLine("\nAll SVG images passed validation. No unsupported elements were found.");
                }
                else
                {
                    Console.WriteLine("\nOne or more SVG images contain unsupported elements. Review the saved files.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Parses SVG content and returns a list of element names that are considered unsupported.
        /// </summary>
        /// <param name="svgContent">The raw SVG XML string.</param>
        /// <returns>List of unsupported element names found in the SVG.</returns>
        private static List<string> ValidateSvg(string svgContent)
        {
            var unsupportedFound = new List<string>();

            try
            {
                // Load SVG into XDocument. Preserve whitespace to avoid issues with namespaces.
                XDocument doc = XDocument.Parse(
                    svgContent,
                    System.Xml.Linq.LoadOptions.PreserveWhitespace | System.Xml.Linq.LoadOptions.SetLineInfo);

                // Traverse all elements in the document
                foreach (XElement element in doc.Descendants())
                {
                    string localName = element.Name.LocalName;
                    if (UnsupportedSvgElements.Contains(localName))
                    {
                        unsupportedFound.Add(localName);
                    }
                }
            }
            catch (Exception parseEx)
            {
                // If the SVG cannot be parsed, treat it as a failure.
                Console.WriteLine($"    Error parsing SVG content: {parseEx.Message}");
                unsupportedFound.Add("InvalidSvgStructure");
            }

            return unsupportedFound;
        }
    }
}