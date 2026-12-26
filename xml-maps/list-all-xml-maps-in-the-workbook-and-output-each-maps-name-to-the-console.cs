using System;
using System.IO;
using Aspose.Cells;

namespace ListXmlMapsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            string workbookPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                // Default path – adjust as needed.
                workbookPath = "input.xlsx";
            }

            // Verify that the file exists.
            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: The workbook file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Access the collection of XML maps.
                XmlMapCollection xmlMaps = workbook.Worksheets.XmlMaps;

                // Check if any XML maps are present.
                if (xmlMaps.Count == 0)
                {
                    Console.WriteLine("No XML maps found in the workbook.");
                }
                else
                {
                    Console.WriteLine($"Found {xmlMaps.Count} XML map(s) in \"{Path.GetFileName(workbookPath)}\":");
                    for (int i = 0; i < xmlMaps.Count; i++)
                    {
                        XmlMap map = xmlMaps[i];
                        // The Name property may be empty if not set; handle gracefully.
                        string mapName = string.IsNullOrEmpty(map.Name) ? "(Unnamed)" : map.Name;
                        Console.WriteLine($"- Map {i + 1}: {mapName}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}