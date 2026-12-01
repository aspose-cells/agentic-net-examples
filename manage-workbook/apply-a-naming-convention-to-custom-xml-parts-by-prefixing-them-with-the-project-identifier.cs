// Title: Applying a project‑specific prefix to custom XML part IDs in an Excel workbook with Aspose.Cells for .NET
// Common Searches: asp.net add project prefix to custom xml part ids in an xlsx using aspose.cells | c# rename custom xml parts in an Excel file with a naming convention | how to set a custom xml part identifier prefix in Aspose.Cells workbook | ensure custom xml part IDs contain project identifier when saving workbook | prefix custom xml part ids programmatically with Aspose.Cells .NET
// Tags: custom xml part identifier prefixing with Aspose.Cells | project‑based naming convention for Excel custom xml parts | c# update custom xml part ids in workbook | asp.net workbook custom xml part management | excel xlsx custom xml part id manipulation using Aspose

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup;

namespace CustomXmlPartNaming
{
    // The example loads an Excel workbook, adds a sample custom XML part if none exist, then iterates through all custom XML parts, generates missing IDs, and prefixes each part's ID with a supplied project identifier (e.g., "MyProject_") unless the prefix is already present, finally saving the modified workbook to the designated output file.
    class Program
    {
        /// <param name="args">
        /// args[0] - Project identifier (e.g., "MyProject").
        /// args[1] - Input workbook path (e.g., "input.xlsx").
        /// args[2] - Output workbook path (e.g., "output.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate and obtain arguments
                string projectId = args.Length > 0 && !string.IsNullOrWhiteSpace(args[0])
                    ? args[0].Trim()
                    : "MyProject";

                string inputPath = args.Length > 1 && !string.IsNullOrWhiteSpace(args[1])
                    ? args[1].Trim()
                    : "input.xlsx";

                string outputPath = args.Length > 2 && !string.IsNullOrWhiteSpace(args[2])
                    ? args[2].Trim()
                    : "output.xlsx";

                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                CustomXmlPartCollection xmlParts = workbook.CustomXmlParts;

                // If there are no custom XML parts, add a sample one for demonstration
                if (xmlParts.Count == 0)
                {
                    Console.WriteLine("No custom XML parts found. Adding a sample part.");
                    string sampleXml = "<root><item>Sample Data</item></root>";
                    byte[] dataBytes = Encoding.UTF8.GetBytes(sampleXml);
                    // Adding without a schema (null) is acceptable
                    xmlParts.Add(dataBytes, null);
                }

                // Apply naming convention
                for (int i = 0; i < xmlParts.Count; i++)
                {
                    CustomXmlPart part = xmlParts[i];
                    string originalId = part.ID ?? Guid.NewGuid().ToString();

                    // Ensure we have a non‑empty original ID
                    if (string.IsNullOrWhiteSpace(originalId))
                    {
                        originalId = Guid.NewGuid().ToString();
                        part.ID = originalId;
                        Console.WriteLine($"Generated missing ID for part {i}: {originalId}");
                    }

                    // Check if the ID already contains the prefix
                    string expectedPrefix = $"{projectId}_";
                    if (!originalId.StartsWith(expectedPrefix, StringComparison.Ordinal))
                    {
                        string newId = $"{expectedPrefix}{originalId}";
                        part.ID = newId;
                        Console.WriteLine($"Part {i}: ID updated from \"{originalId}\" to \"{newId}\"");
                    }
                    else
                    {
                        Console.WriteLine($"Part {i}: ID already follows convention -> \"{originalId}\"");
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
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
