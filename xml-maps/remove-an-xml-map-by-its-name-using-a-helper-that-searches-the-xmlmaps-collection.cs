using System;
using System.IO;
using Aspose.Cells;

namespace RemoveXmlMapDemo
{
    class Program
    {
        /// <summary>
        /// Searches an XmlMapCollection for a map with the specified name.
        /// Returns the XmlMap if found; otherwise, returns null.
        /// </summary>
        /// <param name="maps">The collection of XmlMap objects.</param>
        /// <param name="name">The name of the XmlMap to find.</param>
        /// <returns>The matching XmlMap or null.</returns>
        private static XmlMap FindXmlMapByName(XmlMapCollection maps, string name)
        {
            if (maps == null) throw new ArgumentNullException(nameof(maps));
            if (string.IsNullOrEmpty(name)) throw new ArgumentException("Map name must be provided.", nameof(name));

            foreach (XmlMap map in maps)
            {
                if (string.Equals(map.Name, name, StringComparison.OrdinalIgnoreCase))
                {
                    return map;
                }
            }

            return null;
        }

        static void Main(string[] args)
        {
            // Paths – adjust as needed.
            string workbookPath = "SampleWorkbook.xlsx";
            string outputPath = "SampleWorkbook_Modified.xlsx";
            string tempXsdPath = "TempSchema.xsd";

            // Ensure a sample workbook exists. If not, create one and add a dummy XML map.
            Workbook workbook;
            if (File.Exists(workbookPath))
            {
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook from '{workbookPath}'.");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook.");

                // Create a simple XSD schema file for demonstration.
                string xsdContent = @"<?xml version='1.0' encoding='utf-8'?>
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Root'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Item' maxOccurs='unbounded'>
          <xs:complexType>
            <xs:sequence>
              <xs:element name='Name' type='xs:string' />
              <xs:element name='Value' type='xs:int' />
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";
                File.WriteAllText(tempXsdPath, xsdContent);
                Console.WriteLine($"Temporary XSD schema written to '{tempXsdPath}'.");

                // Add the XML map to the workbook.
                int mapIndex = workbook.Worksheets.XmlMaps.Add(tempXsdPath);
                XmlMap addedMap = workbook.Worksheets.XmlMaps[mapIndex];
                addedMap.Name = "DemoMap";
                Console.WriteLine($"Added XML map with name '{addedMap.Name}'.");
            }

            // The name of the XML map we want to remove.
            string mapNameToRemove = "DemoMap";

            // Locate the map using the helper.
            XmlMap mapToRemove = FindXmlMapByName(workbook.Worksheets.XmlMaps, mapNameToRemove);

            if (mapToRemove != null)
            {
                // Determine its index in the collection.
                int mapIndex = workbook.Worksheets.XmlMaps.IndexOf(mapToRemove);
                // Remove the map.
                workbook.Worksheets.XmlMaps.RemoveAt(mapIndex);
                Console.WriteLine($"Successfully removed XML map '{mapNameToRemove}'.");
            }
            else
            {
                Console.WriteLine($"XML map '{mapNameToRemove}' was not found in the workbook.");
            }

            // Save the modified workbook.
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Modified workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }

            // Clean up temporary XSD file if it was created.
            if (File.Exists(tempXsdPath))
            {
                try
                {
                    File.Delete(tempXsdPath);
                    Console.WriteLine($"Temporary XSD file '{tempXsdPath}' deleted.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Could not delete temporary XSD file: {ex.Message}");
                }
            }
        }
    }
}