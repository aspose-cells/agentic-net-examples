using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths for the input workbook, XML schema, and output workbook.
        string inputWorkbookPath = "InputWorkbook.xlsx";
        string xmlSchemaPath = "sample.xsd";
        string outputWorkbookPath = "ModifiedWorkbook.xlsx";

        // Verify that the required files exist before proceeding.
        if (!File.Exists(inputWorkbookPath))
        {
            Console.WriteLine($"Error: The input workbook file \"{inputWorkbookPath}\" was not found.");
            return;
        }

        if (!File.Exists(xmlSchemaPath))
        {
            Console.WriteLine($"Error: The XML schema file \"{xmlSchemaPath}\" was not found.");
            return;
        }

        try
        {
            // Load the existing workbook.
            Workbook workbook = new Workbook(inputWorkbookPath);

            // Access the collection of XML maps associated with the workbook.
            XmlMapCollection xmlMaps = workbook.Worksheets.XmlMaps;

            // Add a new XML map using the provided XSD file.
            int newMapIndex = xmlMaps.Add(xmlSchemaPath);
            XmlMap newXmlMap = xmlMaps[newMapIndex];
            Console.WriteLine($"Added new XML map. Index: {newMapIndex}, Name: {newXmlMap.Name}");

            // Rename the newly added XML map.
            string renamedMapName = "MyDataMap";
            newXmlMap.Name = renamedMapName;
            Console.WriteLine($"Renamed XML map to \"{newXmlMap.Name}\".");

            // Demonstrate modification of an existing map if one already exists.
            if (xmlMaps.Count > 1)
            {
                XmlMap existingMap = xmlMaps[0];
                Console.WriteLine($"Existing map before modification: Name = {existingMap.Name}, RootElement = {existingMap.RootElementName}");

                // Example modification: append a suffix to the map name.
                existingMap.Name = existingMap.Name + "_Modified";
                Console.WriteLine($"Existing map after modification: Name = {existingMap.Name}");
            }

            // Persist the changes by saving the workbook.
            workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputWorkbookPath}\".");
        }
        catch (Exception ex)
        {
            // Output any exception details; do not hide failures.
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}