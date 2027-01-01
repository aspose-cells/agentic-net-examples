// Title: Programmatically import a custom ribbon XML file into an existing Excel workbook using Aspose.Cells for .NET
// Common Searches: how to embed customUI.xml into an existing .xlsx with Aspose.Cells C# | Aspose.Cells add custom ribbon markup to a workbook programmatically | replace or add a custom XML part in an Excel file using Aspose.Cells .NET | load external ribbon definition and save workbook with custom UI using Aspose.Cells | C# code to attach custom ribbon XML to an existing Excel workbook
// Tags: add custom XML part to Excel workbook Aspose.Cells | replace customUI part in .xlsx using Aspose.Cells | load external ribbon XML Aspose.Cells C# | save workbook with custom ribbon markup Aspose.Cells | custom ribbon integration Aspose.Cells .NET

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup;   // Required for CustomXmlPart and related classes

namespace ImportCustomRibbonXml
{
    // The example loads an existing workbook, reads a custom ribbon XML file, converts it to UTF‑8 bytes, and either replaces an existing CustomXmlPart with ID "customUI" or adds a new one. The modified workbook is then saved to a specified output path, with full argument validation and output directory handling.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source workbook (e.g., "input.xlsx").
        /// args[1] - Path to the custom ribbon XML file (e.g., "customUI.xml").
        /// args[2] - (Optional) Path for the output workbook (e.g., "output.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ImportCustomRibbonXml <workbookPath> <ribbonXmlPath> [outputWorkbookPath]");
                return;
            }

            string workbookPath = args[0];
            string ribbonXmlPath = args[1];
            string outputPath = args.Length >= 3
                ? args[2]
                : Path.Combine(
                    Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory,
                    Path.GetFileNameWithoutExtension(workbookPath) + "_WithRibbon" + Path.GetExtension(workbookPath));

            // Verify source files exist
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            if (!File.Exists(ribbonXmlPath))
            {
                Console.WriteLine($"Error: Ribbon XML file not found at '{ribbonXmlPath}'.");
                return;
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
                Console.WriteLine($"Error creating output directory: {dirEx.Message}");
                return;
            }

            try
            {
                // Load the existing workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook '{workbookPath}' successfully.");

                // Read the ribbon XML content
                string ribbonXml = File.ReadAllText(ribbonXmlPath);
                if (string.IsNullOrWhiteSpace(ribbonXml))
                {
                    Console.WriteLine("Error: Ribbon XML file is empty.");
                    return;
                }

                // Convert XML string to UTF‑8 byte array (CustomXmlPart expects byte[])
                byte[] ribbonData = Encoding.UTF8.GetBytes(ribbonXml);

                // Try to locate an existing custom XML part with Id "customUI"
                CustomXmlPart existingPart = workbook.CustomXmlParts.SelectByID("customUI");

                if (existingPart != null)
                {
                    // Replace existing part content
                    existingPart.Data = ribbonData;
                    Console.WriteLine("Replaced existing 'customUI' XML part with new ribbon definition.");
                }
                else
                {
                    // Add a new custom XML part (schema data is optional, pass null)
                    int partIndex = workbook.CustomXmlParts.Add(ribbonData, null);
                    CustomXmlPart newPart = workbook.CustomXmlParts[partIndex];
                    newPart.ID = "customUI";
                    Console.WriteLine("Added new 'customUI' XML part to the workbook.");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with custom ribbon XML at '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
