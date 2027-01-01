using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WordArtHtmlConverter
{
    class Program
    {
        /// <summary>
        /// Entry point. Converts an Excel workbook that may contain WordArt shapes and gradient fills
        /// into an HTML file. Gradient fills are translated into CSS linear‑gradient definitions.
        /// </summary>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Validate input arguments
            // -----------------------------------------------------------------
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WordArtHtmlConverter <input.xlsx> <output.html>");
                return;
            }

            string inputPath = args[0];
            string outputHtmlPath = args[1];
            string outputCssPath = Path.ChangeExtension(outputHtmlPath, ".css");

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 2. Load the workbook
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // -----------------------------------------------------------------
                // 3. Scan all shapes for WordArt and gradient fills
                // -----------------------------------------------------------------
                var gradientCssRules = new List<string>();
                var shapeToCssClass = new Dictionary<string, string>();

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    ShapeCollection shapes = sheet.Shapes;
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];
                        string shapeId = $"shape_{sheet.Index}_{i}"; // deterministic identifier

                        // -------------------------------------------------------------
                        // 3a. Detect WordArt – we only log it; Aspose renders it as an image.
                        // -------------------------------------------------------------
                        if (shape.IsWordArt)
                        {
                            Console.WriteLine($"Found WordArt shape on sheet \"{sheet.Name}\" (index {i}).");
                        }

                        // -------------------------------------------------------------
                        // 3b. Detect gradient fill and build CSS linear‑gradient rule.
                        // -------------------------------------------------------------
                        if (shape.Fill != null && shape.Fill.FillType == FillType.Gradient)
                        {
                            // Aspose.Cells provides up to three gradient colors. We'll use the first two.
                            Color startColor = shape.Fill.GradientColor1; // GradientColor1 returns Color
                            Color endColor   = shape.Fill.GradientColor2; // GradientColor2 returns Color

                            // GradientDegree is in degrees (0‑360). CSS expects angle in deg.
                            double angle = shape.Fill.GradientDegree;

                            // Build CSS class name – ensure it is a valid identifier.
                            string cssClass = $"grad_{sheet.Index}_{i}";
                            shapeToCssClass[shapeId] = cssClass;

                            string cssRule = $".{cssClass} {{ background: linear-gradient({angle}deg, {ColorToCss(startColor)}, {ColorToCss(endColor)}); }}";
                            gradientCssRules.Add(cssRule);

                            Console.WriteLine($"Gradient shape detected on sheet \"{sheet.Name}\" (index {i}) – CSS class \"{cssClass}\" generated.");
                        }
                    }
                }

                // -----------------------------------------------------------------
                // 4. Save workbook as HTML
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = false,
                    ExportImagesAsBase64 = true
                };

                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"Workbook saved as HTML to \"{outputHtmlPath}\".");

                // -----------------------------------------------------------------
                // 5. Post‑process the HTML to inject gradient CSS and replace shape styles
                // -----------------------------------------------------------------
                string htmlContent;
                try
                {
                    htmlContent = File.ReadAllText(outputHtmlPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error reading generated HTML file: {ex.Message}");
                    return;
                }

                // 5a. Insert a <link> to the external CSS file just before </head>
                int headCloseIdx = htmlContent.IndexOf("</head>", StringComparison.OrdinalIgnoreCase);
                string linkTag = $"<link rel=\"stylesheet\" type=\"text/css\" href=\"{Path.GetFileName(outputCssPath)}\" />\n";
                if (headCloseIdx >= 0)
                {
                    htmlContent = htmlContent.Insert(headCloseIdx, linkTag);
                }
                else
                {
                    // Fallback – prepend at the very beginning.
                    htmlContent = linkTag + htmlContent;
                }

                // 5b. Replace each gradient shape's inline style with the generated CSS class.
                foreach (var kvp in shapeToCssClass)
                {
                    string shapeDivId = kvp.Key; // e.g., "shape_0_2"
                    string cssClass = kvp.Value;

                    string searchPattern = $"id=\"{shapeDivId}\"";
                    int idPos = htmlContent.IndexOf(searchPattern, StringComparison.Ordinal);
                    if (idPos < 0)
                    {
                        Console.WriteLine($"Warning: Could not locate HTML element with id \"{shapeDivId}\".");
                        continue;
                    }

                    int tagStart = htmlContent.LastIndexOf('<', idPos);
                    int tagEnd = htmlContent.IndexOf('>', idPos);
                    if (tagStart < 0 || tagEnd < 0)
                    {
                        Console.WriteLine($"Warning: Malformed HTML around shape id \"{shapeDivId}\".");
                        continue;
                    }

                    string originalTag = htmlContent.Substring(tagStart, tagEnd - tagStart + 1);
                    string modifiedTag;

                    if (originalTag.Contains("class=\""))
                    {
                        // Append to existing class list
                        modifiedTag = originalTag.Replace("class=\"", $"class=\"{cssClass} ");
                    }
                    else
                    {
                        // Add new class attribute before the closing '>'
                        modifiedTag = originalTag.Insert(originalTag.Length - 1, $" class=\"{cssClass}\"");
                    }

                    // Remove any inline background style that Aspose may have added.
                    modifiedTag = Regex.Replace(
                        modifiedTag,
                        @"background\s*:\s*#[0-9A-Fa-f]{6}\s*;?",
                        string.Empty,
                        RegexOptions.IgnoreCase);

                    htmlContent = htmlContent.Remove(tagStart, originalTag.Length).Insert(tagStart, modifiedTag);
                }

                // 5c. Write the modified HTML back to file.
                try
                {
                    File.WriteAllText(outputHtmlPath, htmlContent, Encoding.UTF8);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error writing modified HTML file: {ex.Message}");
                    return;
                }
                Console.WriteLine("HTML post‑processing completed.");

                // -----------------------------------------------------------------
                // 6. Write the generated CSS file (gradient definitions)
                // -----------------------------------------------------------------
                try
                {
                    if (gradientCssRules.Count > 0)
                    {
                        File.WriteAllLines(outputCssPath, gradientCssRules, Encoding.UTF8);
                        Console.WriteLine($"Gradient CSS written to \"{outputCssPath}\".");
                    }
                    else
                    {
                        // No gradients – still create an empty CSS file to keep the <link> valid.
                        File.WriteAllText(outputCssPath, "/* No gradient fills detected */", Encoding.UTF8);
                        Console.WriteLine("No gradient fills detected – empty CSS file created.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error writing CSS file: {ex.Message}");
                }

                Console.WriteLine("Conversion finished successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Converts a System.Drawing.Color to a CSS hex string, e.g. "#FF00AA".
        /// </summary>
        private static string ColorToCss(Color color)
        {
            // Ensure we output 6‑digit hex (ignore alpha for CSS background).
            return $"#{color.R:X2}{color.G:X2}{color.B:X2}";
        }
    }
}