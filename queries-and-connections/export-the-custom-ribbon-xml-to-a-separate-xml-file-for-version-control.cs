// Title: Export a workbook's custom ribbon XML to an external .xml file with Aspose.Cells for .NET
// Common Searches: how to extract the custom ribbon XML from an Excel file using Aspose.Cells C# | Aspose.Cells export custom UI part to separate XML file | save custom ribbon markup from a workbook to disk with .NET | retrieve CustomXmlPart whose ID starts with customUI using Aspose.Cells | command line tool to export Excel custom ribbon definition to XML
// Tags: export custom ribbon xml Aspose.Cells | customxmlpart extraction C# | save workbook custom UI markup to file | Aspose.Cells custom ribbon definition export | command line Aspose.Cells custom xml extraction

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup;

namespace ExportCustomRibbon
{
    // A console utility that takes an Excel workbook path and an output .xml path, loads the workbook with Aspose.Cells, locates the CustomXmlPart whose ID begins with "customUI", reads its UTF‑8 data, creates the target directory if needed, and writes the custom ribbon XML to the specified file while handling errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ExportCustomRibbon <inputWorkbookPath> <outputXmlPath>");
                return;
            }

            string workbookPath = args[0];
            string outputXmlPath = args[1];

            // Ensure the input workbook exists
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // The custom ribbon UI is stored as a CustomXmlPart with Id starting with "customUI"
                string ribbonXml = null;
                foreach (CustomXmlPart part in workbook.CustomXmlParts)
                {
                    if (!string.IsNullOrEmpty(part.ID) &&
                        part.ID.StartsWith("customUI", StringComparison.OrdinalIgnoreCase) &&
                        part.Data != null)
                    {
                        ribbonXml = Encoding.UTF8.GetString(part.Data);
                        Console.WriteLine($"Found custom UI part with Id '{part.ID}'.");
                        break;
                    }
                }

                if (string.IsNullOrEmpty(ribbonXml))
                {
                    Console.WriteLine("No custom ribbon XML found in the workbook.");
                    return;
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputXmlPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Write the XML to the specified file
                File.WriteAllText(outputXmlPath, ribbonXml);
                Console.WriteLine($"Custom ribbon XML exported successfully to '{outputXmlPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the custom ribbon XML:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
