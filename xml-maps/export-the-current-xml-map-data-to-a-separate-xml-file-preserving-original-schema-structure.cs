using System;
using System.IO;
using Aspose.Cells;

namespace ExportXmlMapDemo
{
    class Program
    {
        /// <summary>
        /// Exports the XML map data from an Excel workbook to a separate .xml file,
        /// preserving the original schema structure.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the source Excel workbook (e.g., "input.xlsx").
        /// args[1] - (Optional) Name of the XML map to export. If omitted, the first map is used.
        /// args[2] - (Optional) Path for the output XML file. If omitted, "<workbookName>_Exported.xml" is used.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 1)
                {
                    Console.WriteLine("Usage: ExportXmlMapDemo <WorkbookPath> [XmlMapName] [OutputXmlPath]");
                    return;
                }

                string workbookPath = args[0];
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook '{Path.GetFileName(workbookPath)}' loaded successfully.");

                // Ensure there is at least one XML map in the workbook
                if (workbook.Worksheets.XmlMaps.Count == 0)
                {
                    Console.WriteLine("Error: No XML maps are defined in the workbook.");
                    return;
                }

                // Determine which XML map to export
                string mapName;
                if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
                {
                    mapName = args[1];
                    // Verify that the requested map exists
                    bool mapExists = false;
                    foreach (XmlMap xm in workbook.Worksheets.XmlMaps)
                    {
                        if (string.Equals(xm.Name, mapName, StringComparison.OrdinalIgnoreCase))
                        {
                            mapExists = true;
                            break;
                        }
                    }

                    if (!mapExists)
                    {
                        Console.WriteLine($"Error: XML map named '{mapName}' was not found in the workbook.");
                        return;
                    }
                }
                else
                {
                    // Use the first map if no name is supplied
                    mapName = workbook.Worksheets.XmlMaps[0].Name;
                    Console.WriteLine($"No XML map name supplied. Using the first map: '{mapName}'.");
                }

                // Determine output XML file path
                string outputXmlPath;
                if (args.Length >= 3 && !string.IsNullOrWhiteSpace(args[2]))
                {
                    outputXmlPath = args[2];
                }
                else
                {
                    string workbookDir = Path.GetDirectoryName(workbookPath) ?? Directory.GetCurrentDirectory();
                    string workbookBase = Path.GetFileNameWithoutExtension(workbookPath);
                    outputXmlPath = Path.Combine(workbookDir, $"{workbookBase}_Exported.xml");
                }

                // Export the XML map data
                workbook.ExportXml(mapName, outputXmlPath);
                Console.WriteLine($"XML map '{mapName}' exported successfully to '{outputXmlPath}'.");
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