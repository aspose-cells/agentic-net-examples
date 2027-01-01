using System;
using System.IO;
using Aspose.Cells;

namespace UpdateXmlMapDemo
{
    class Program
    {
        /// <summary>
        /// Updates an existing XML map in a workbook by removing it and re‑adding a new map
        /// with the same name but a different XSD schema.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the source workbook (e.g., "input.xlsx")
        /// args[1] - Path to the new XSD schema file (e.g., "newSchema.xsd")
        /// args[2] - Path where the updated workbook will be saved (e.g., "output.xlsx")
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: UpdateXmlMapDemo <workbookPath> <newXsdPath> <outputPath>");
                return;
            }

            string workbookPath = args[0];
            string newXsdPath = args[1];
            string outputPath = args[2];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            if (!File.Exists(newXsdPath))
            {
                Console.WriteLine($"Error: XSD file not found at '{newXsdPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Access the collection of XML maps for the workbook
                XmlMapCollection xmlMaps = workbook.Worksheets.XmlMaps;

                // Determine if there is at least one existing map
                if (xmlMaps.Count == 0)
                {
                    Console.WriteLine("No XML maps exist in the workbook. Adding a new map.");
                }

                // Store the name of the first map (or any map you wish to replace)
                string existingMapName = null;
                int mapIndexToReplace = -1;

                for (int i = 0; i < xmlMaps.Count; i++)
                {
                    XmlMap map = xmlMaps[i];
                    // Choose the map you want to replace; here we pick the first one
                    existingMapName = map.Name;
                    mapIndexToReplace = i;
                    break;
                }

                // If a map was found, remove it
                if (mapIndexToReplace >= 0)
                {
                    xmlMaps.RemoveAt(mapIndexToReplace);
                    Console.WriteLine($"Removed existing XML map '{existingMapName}'.");
                }

                // Read the new XSD schema content
                string newXsdContent = File.ReadAllText(newXsdPath);

                // Add the new XML map using the XSD content
                int newMapIndex = xmlMaps.Add(newXsdContent);
                XmlMap newMap = xmlMaps[newMapIndex];

                // Preserve the original name (or assign a new one if none existed)
                if (!string.IsNullOrEmpty(existingMapName))
                {
                    newMap.Name = existingMapName;
                }
                else
                {
                    // If there was no previous map, give it a default name
                    newMap.Name = Path.GetFileNameWithoutExtension(newXsdPath);
                }

                Console.WriteLine($"Added new XML map with name '{newMap.Name}' using schema '{newXsdPath}'.");

                // Save the updated workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while updating the XML map:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}