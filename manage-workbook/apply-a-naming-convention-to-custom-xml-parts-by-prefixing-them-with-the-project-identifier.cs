// Title: Apply a project identifier prefix to custom XML part IDs in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add project prefix to custom XML part IDs | Rename custom XML part identifiers in an Excel file with a project code using .NET | Generate missing GUID for custom XML parts and prefix with project identifier in Aspose.Cells | Apply naming convention to custom XML parts in a workbook via C# | Ensure custom XML part IDs include a project identifier when processing Excel workbooks
// Tags: custom xml part identifier prefix Aspose.Cells | naming convention for workbook custom xml parts | auto-generate GUID for missing custom xml part ID | project code prefix for Excel custom xml parts | modify custom xml part IDs in .NET workbook

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup;

namespace CustomXmlPartNaming
{
    // The example loads an Excel workbook, iterates through its CustomXmlPartCollection, generates a GUID for any part lacking an ID, and prepends the supplied project identifier (followed by an underscore) to each part's ID if not already present, then saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: CustomXmlPartNaming <inputWorkbook> <outputWorkbook> <projectId>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string projectId = args[2];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Access the collection of custom XML parts
                CustomXmlPartCollection xmlParts = workbook.CustomXmlParts;

                if (xmlParts.Count == 0)
                {
                    Console.WriteLine("No custom XML parts found in the workbook.");
                }
                else
                {
                    Console.WriteLine($"Found {xmlParts.Count} custom XML part(s). Applying naming convention...");

                    for (int i = 0; i < xmlParts.Count; i++)
                    {
                        CustomXmlPart part = xmlParts[i];

                        // Ensure the part has an ID; if not, generate a new GUID
                        string originalId = part.ID;
                        if (string.IsNullOrWhiteSpace(originalId))
                        {
                            originalId = Guid.NewGuid().ToString();
                            part.ID = originalId;
                            Console.WriteLine($"Part {i}: Generated missing ID -> {originalId}");
                        }

                        // Check if the ID already contains the project prefix
                        string expectedPrefix = $"{projectId}_";
                        if (!originalId.StartsWith(expectedPrefix, StringComparison.OrdinalIgnoreCase))
                        {
                            string newId = expectedPrefix + originalId;
                            part.ID = newId;
                            Console.WriteLine($"Part {i}: ID changed from \"{originalId}\" to \"{newId}\"");
                        }
                        else
                        {
                            Console.WriteLine($"Part {i}: ID already prefixed with project identifier.");
                        }

                        // Optional: demonstrate that the XML data itself can also be renamed or processed.
                        // Here we simply ensure the data is UTF-8 encoded text for visibility.
                        if (part.Data != null && part.Data.Length > 0)
                        {
                            string xmlContent = Encoding.UTF8.GetString(part.Data);
                            // No modification to the XML content is required for naming convention,
                            // but you could add a comment or attribute if needed.
                            // Example (commented out):
                            // xmlContent = $"<!-- Project: {projectId} -->\n{xmlContent}";
                            // part.Data = Encoding.UTF8.GetBytes(xmlContent);
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with updated custom XML part IDs to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
