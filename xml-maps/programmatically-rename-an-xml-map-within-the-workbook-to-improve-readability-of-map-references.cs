using System;
using Aspose.Cells;

namespace RenameXmlMapDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: RenameXmlMapDemo <inputWorkbookPath> <xmlSchemaPath> <newXmlMapName> [outputWorkbookPath]");
                Console.WriteLine("Example: RenameXmlMapDemo input.xlsx schema.xsd NewMapName output.xlsx");
                return;
            }

            string inputWorkbookPath = args[0];
            string xmlSchemaPath = args[1];
            string newXmlMapName = args[2];
            string outputWorkbookPath = args.Length >= 4 ? args[3] : "RenamedXmlMap.xlsx";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputWorkbookPath);
                Console.WriteLine($"Loaded workbook: {inputWorkbookPath}");

                // Access the XmlMap collection
                XmlMapCollection xmlMaps = workbook.Worksheets.XmlMaps;

                // If there are no XmlMaps, add one from the provided schema
                if (xmlMaps.Count == 0)
                {
                    int mapIndex = xmlMaps.Add(xmlSchemaPath);
                    Console.WriteLine($"Added XmlMap from schema: {xmlSchemaPath} (Index: {mapIndex})");
                }

                // For demonstration, rename the first XmlMap in the collection
                XmlMap mapToRename = xmlMaps[0];
                Console.WriteLine($"Current XmlMap Name: {mapToRename.Name}");

                // Ensure the new name is not empty and does not conflict with existing names
                if (string.IsNullOrWhiteSpace(newXmlMapName))
                {
                    Console.WriteLine("Error: New XmlMap name cannot be empty.");
                    return;
                }

                bool nameExists = false;
                foreach (XmlMap existingMap in xmlMaps)
                {
                    if (existingMap.Name.Equals(newXmlMapName, StringComparison.OrdinalIgnoreCase))
                    {
                        nameExists = true;
                        break;
                    }
                }

                if (nameExists)
                {
                    Console.WriteLine($"Error: An XmlMap with the name \"{newXmlMapName}\" already exists.");
                    return;
                }

                // Rename the map
                mapToRename.Name = newXmlMapName;
                Console.WriteLine($"XmlMap renamed to: {mapToRename.Name}");

                // Save the workbook with the updated XmlMap name
                workbook.Save(outputWorkbookPath);
                Console.WriteLine($"Workbook saved with renamed XmlMap: {outputWorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}