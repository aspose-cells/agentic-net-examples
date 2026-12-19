// Title: Convert an HTML file to Excel (.xlsx) and transfer HTML meta tag values into custom document properties using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells convert HTML to XLSX while preserving meta tag data | How to read <meta> tags from an HTML file and add them as custom document properties in an Excel workbook using Aspose.Cells | Aspose.Cells HtmlLoadOptions example for extracting meta information and saving as .xlsx | Create Excel file from HTML and embed custom properties from meta name attributes in .NET | Command line tool to convert HTML to Excel and map meta tags to workbook custom properties
// Tags: initializing workbook from HTML with Aspose.Cells | embedding HTML meta tags as custom workbook properties | C# regular expression for meta tag parsing | saving workbook as Xlsx with Aspose.Cells | error handling for file path validation in C#

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace HtmlToExcelWithProperties
{
    // The example loads an HTML file into an Aspose.Cells Workbook using HtmlLoadOptions, extracts <meta> tags (name or property) with a C# regular expression, adds each tag as a custom document property (replacing any existing entry), and saves the workbook as an .xlsx file. It supports optional command‑line output paths, creates missing directories, and includes basic error handling.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source HTML file.
        /// args[1] - (Optional) Path to the output Excel file. If omitted, the output will be created in the same folder as the source with the same name and .xlsx extension.
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: HtmlToExcelWithProperties <sourceHtmlPath> [outputExcelPath]");
                return;
            }

            string htmlPath = args[0];
            if (!File.Exists(htmlPath))
            {
                Console.WriteLine($"Error: HTML file not found at '{htmlPath}'.");
                return;
            }

            string outputPath;
            if (args.Length > 1 && !string.IsNullOrWhiteSpace(args[1]))
            {
                outputPath = args[1];
            }
            else
            {
                string directory = Path.GetDirectoryName(htmlPath) ?? Directory.GetCurrentDirectory();
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(htmlPath);
                outputPath = Path.Combine(directory, fileNameWithoutExt + ".xlsx");
            }

            // Ensure the output directory exists
            try
            {
                string outDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.WriteLine("Failed to create output directory:");
                Console.WriteLine(dirEx.Message);
                return;
            }

            try
            {
                // Load HTML into a workbook using HtmlLoadOptions
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                Workbook workbook = new Workbook(htmlPath, loadOptions);

                // Read HTML content safely
                string htmlContent;
                try
                {
                    htmlContent = File.ReadAllText(htmlPath);
                }
                catch (Exception readEx)
                {
                    Console.WriteLine("Failed to read HTML file:");
                    Console.WriteLine(readEx.Message);
                    return;
                }

                // Regex to extract meta tags with name/property attributes
                var metaTagPattern = new Regex(
                    @"<meta\s+(?:name|property)\s*=\s*[""'](?<name>[^""']+)[""']\s+content\s*=\s*[""'](?<content>[^""']*)[""']\s*/?>",
                    RegexOptions.IgnoreCase | RegexOptions.Compiled);

                MatchCollection matches = metaTagPattern.Matches(htmlContent);
                if (matches.Count == 0)
                {
                    Console.WriteLine("No meta tags with name/property attributes were found in the HTML.");
                }
                else
                {
                    foreach (Match match in matches)
                    {
                        string propName = match.Groups["name"].Value.Trim();
                        string propValue = match.Groups["content"].Value.Trim();

                        if (string.IsNullOrEmpty(propName))
                            continue;

                        // Remove existing property with the same name, if any
                        if (workbook.CustomDocumentProperties[propName] != null)
                        {
                            workbook.CustomDocumentProperties.Remove(propName);
                        }

                        // Add the new custom document property
                        workbook.CustomDocumentProperties.Add(propName, propValue);
                        Console.WriteLine($"Added custom document property: {propName} = {propValue}");
                    }
                }

                // Save the workbook as Excel
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"HTML successfully converted to Excel. Output saved at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
