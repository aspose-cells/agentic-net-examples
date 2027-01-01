using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace AsposeCellsXmlMapLinqDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the Excel file (will be created if it does not exist)
                string excelPath = "XmlMapDemo.xlsx";

                // Target namespace to search for
                const string targetNamespace = "http://schemas.example.com/sample";

                // Load existing workbook or create a new one
                Workbook workbook;
                if (File.Exists(excelPath))
                {
                    workbook = new Workbook(excelPath);
                    Console.WriteLine($"Loaded existing workbook: {excelPath}");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook.");
                }

                // Check if a map that contains the target namespace already exists
                bool mapExists = workbook.Worksheets.XmlMaps
                    .Cast<XmlMap>()
                    .Any(m => m.Name != null &&
                              m.Name.IndexOf(targetNamespace, StringComparison.OrdinalIgnoreCase) >= 0);

                if (!mapExists)
                {
                    // Simple XML schema that uses the target namespace
                    string xmlSchema = $@"
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema' targetNamespace='{targetNamespace}' xmlns='{targetNamespace}'>
  <xs:element name='Root'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Item' type='xs:string' minOccurs='0' maxOccurs='unbounded'/>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

                    // Add the XML map to the workbook
                    int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
                    XmlMap addedMap = workbook.Worksheets.XmlMaps[mapIndex];
                    // Use the namespace as part of the map name for later identification
                    addedMap.Name = $"SampleMap_{targetNamespace}";
                    Console.WriteLine($"Added XML map '{addedMap.Name}'.");
                }

                // LINQ query to find all XML maps whose name contains the target namespace
                var matchingMaps = workbook.Worksheets.XmlMaps
                    .Cast<XmlMap>()
                    .Where(m => m.Name != null &&
                                m.Name.IndexOf(targetNamespace, StringComparison.OrdinalIgnoreCase) >= 0)
                    .ToList();

                // Output the results
                if (matchingMaps.Any())
                {
                    Console.WriteLine($"\nXML maps containing the namespace \"{targetNamespace}\":");
                    foreach (var map in matchingMaps)
                    {
                        Console.WriteLine($"- Map Name: {map.Name}");
                    }
                }
                else
                {
                    Console.WriteLine($"\nNo XML maps were found containing the namespace \"{targetNamespace}\".");
                }

                // Save the workbook (persist any changes)
                workbook.Save(excelPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{excelPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}