// Title: Insert a custom XML part and remove unused styles in an Excel workbook with Aspose.Cells for .NET
// Common Searches: how to add a custom XML part to an existing Excel file using Aspose.Cells C# | remove unused cell styles after modifying a workbook with Aspose.Cells .NET | combine custom XML part insertion and style cleanup in a single Aspose.Cells workflow | Aspose.Cells C# example for adding XML data as a custom part and optimizing workbook size | C# code to embed XML data and purge unused styles in an XLSX using Aspose.Cells
// Tags: custom XML part insertion Aspose.Cells | remove unused styles Aspose.Cells | combined XML part and style cleanup pipeline | Aspose.Cells workbook size optimization | C# embed XML data in XLSX with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Markup;

namespace AsposeCellsCustomXmlAndStyleCleanup
{
    // The example loads an existing Excel workbook, reads XML data (and optionally an XSD schema) as byte arrays, adds the XML as a custom XML part with a generated GUID, removes any styles that are not referenced in the workbook, and saves the optimized file—all using Aspose.Cells for .NET.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source Excel file (e.g., "input.xlsx").
        /// args[1] - Path to the XML data file (e.g., "customData.xml").
        /// args[2] - Optional path to the XML schema file (e.g., "customSchema.xsd").
        /// args[3] - Path where the processed workbook will be saved (e.g., "output.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsCustomXmlAndStyleCleanup <excelFile> <xmlDataFile> [xmlSchemaFile] <outputFile>");
                Console.WriteLine("  <excelFile>   - Existing workbook to modify.");
                Console.WriteLine("  <xmlDataFile> - XML data to store as a custom XML part.");
                Console.WriteLine("  [xmlSchemaFile] - (Optional) XML schema associated with the data.");
                Console.WriteLine("  <outputFile>  - Destination workbook file.");
                return;
            }

            string excelPath = args[0];
            string xmlDataPath = args[1];
            string xmlSchemaPath = args.Length == 4 ? args[2] : null;
            string outputPath = args.Length == 4 ? args[3] : args[2];

            // Ensure the source files exist
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                return;
            }

            if (!File.Exists(xmlDataPath))
            {
                Console.WriteLine($"Error: XML data file not found at '{xmlDataPath}'.");
                return;
            }

            if (xmlSchemaPath != null && !File.Exists(xmlSchemaPath))
            {
                Console.WriteLine($"Error: XML schema file not found at '{xmlSchemaPath}'.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Load the workbook
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(excelPath);
                Console.WriteLine($"Loaded workbook '{excelPath}'. Worksheets count: {workbook.Worksheets.Count}");

                // ------------------------------------------------------------
                // 2. Read XML data (and optional schema) as byte arrays
                // ------------------------------------------------------------
                byte[] xmlDataBytes = File.ReadAllBytes(xmlDataPath);
                byte[] xmlSchemaBytes = null;

                if (xmlSchemaPath != null)
                {
                    xmlSchemaBytes = File.ReadAllBytes(xmlSchemaPath);
                }

                // ------------------------------------------------------------
                // 3. Add the custom XML part
                // ------------------------------------------------------------
                int partIndex = workbook.CustomXmlParts.Add(xmlDataBytes, xmlSchemaBytes);
                CustomXmlPart addedPart = workbook.CustomXmlParts[partIndex];

                // Assign a meaningful ID (GUID) if you need to reference it later.
                string partId = Guid.NewGuid().ToString();
                addedPart.ID = partId;

                Console.WriteLine($"Added custom XML part at index {partIndex} with ID {partId}.");
                Console.WriteLine($"Current custom XML parts count: {workbook.CustomXmlParts.Count}");

                // ------------------------------------------------------------
                // 4. Perform style cleanup
                // ------------------------------------------------------------
                // Remove unused styles from the workbook.
                workbook.RemoveUnusedStyles();
                Console.WriteLine("Style cleanup completed. Unused styles have been removed.");

                // ------------------------------------------------------------
                // 5. Save the modified workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any exception that occurs during processing.
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
