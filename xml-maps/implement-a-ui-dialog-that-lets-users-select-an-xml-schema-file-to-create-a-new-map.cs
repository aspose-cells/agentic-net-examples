using System;
using System.IO;
using Aspose.Cells;

namespace XmlMapCreator
{
    static class Program
    {
        [STAThread]
        static void Main()
        {
            try
            {
                // Prompt user to enter the path of the XML schema (XSD) file
                Console.WriteLine("Enter the full path to the XML Schema (XSD) file:");
                string schemaPath = Console.ReadLine()?.Trim();

                // Validate the input
                if (string.IsNullOrEmpty(schemaPath))
                {
                    Console.WriteLine("No path entered. Exiting.");
                    return;
                }

                if (!File.Exists(schemaPath))
                {
                    Console.WriteLine($"File not found: \"{schemaPath}\". Exiting.");
                    return;
                }

                Console.WriteLine($"Selected schema: {schemaPath}");

                // Create a new empty workbook
                Workbook workbook = new Workbook();

                // Add the XML map using the selected schema file
                // XmlMapCollection.Add(string) returns the index of the newly added map
                int mapIndex = workbook.Worksheets.XmlMaps.Add(schemaPath);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                // Output information about the created map
                Console.WriteLine("XML Map added successfully.");
                Console.WriteLine($"  Index       : {mapIndex}");
                Console.WriteLine($"  Name        : {xmlMap.Name}");
                Console.WriteLine($"  Root Element: {xmlMap.RootElementName}");

                // Save the workbook to verify that the map persists
                string outputFile = "WorkbookWithXmlMap.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                // Report any errors without hiding them
                Console.WriteLine("An error occurred while creating the XML map:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}