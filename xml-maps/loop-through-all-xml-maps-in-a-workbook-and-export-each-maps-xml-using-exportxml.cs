using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the workbook file path.
        // If a path is supplied as a command‑line argument it is used,
        // otherwise a default file name "input.xlsx" in the executable folder is assumed.
        string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(workbookPath);

            // Access the collection of XML maps attached to the workbook.
            XmlMapCollection xmlMaps = workbook.Worksheets.XmlMaps;

            if (xmlMaps.Count == 0)
            {
                Console.WriteLine("No XML maps are defined in the workbook.");
                return;
            }

            // Create an output folder next to the source workbook.
            string outputFolder = Path.Combine(Path.GetDirectoryName(workbookPath) ?? "", "ExportedXmlMaps");
            Directory.CreateDirectory(outputFolder);

            // Loop through each XmlMap and export its XML representation.
            foreach (XmlMap map in xmlMaps)
            {
                // Ensure the map name can be used as a file name.
                string safeMapName = MakeFileNameSafe(map.Name);
                string outputPath = Path.Combine(outputFolder, $"{safeMapName}.xml");

                // Export the XML data linked to this map.
                workbook.ExportXml(map.Name, outputPath);

                Console.WriteLine($"Exported XML map '{map.Name}' to '{outputPath}'.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }

    // Helper to replace characters that are illegal in file names.
    private static string MakeFileNameSafe(string name)
    {
        if (string.IsNullOrEmpty(name))
            return "UnnamedMap";

        foreach (char invalid in Path.GetInvalidFileNameChars())
        {
            name = name.Replace(invalid, '_');
        }
        return name;
    }
}