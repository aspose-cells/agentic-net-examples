using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsXmlMapDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary files
            string tempFolder = Path.Combine(Path.GetTempPath(), "AsposeCellsXmlMapDemo");
            Directory.CreateDirectory(tempFolder);
            string schemaPath = Path.Combine(tempFolder, "sample.xsd");
            string outputXmlPath = Path.Combine(tempFolder, "mappedOutput.xml");

            // Simple XSD schema defining a root element <Data> with a repeating <Item> that has a <Name> element
            string xsdContent = @"
<?xml version='1.0' encoding='utf-8'?>
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Data'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Item' maxOccurs='unbounded'>
          <xs:complexType>
            <xs:sequence>
              <xs:element name='Name' type='xs:string'/>
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

            // Write the XSD to a temporary file
            try
            {
                File.WriteAllText(schemaPath, xsdContent);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write schema file: {ex.Message}");
                return;
            }

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add the XML map based on the XSD schema file
                int mapIndex = workbook.Worksheets.XmlMaps.Add(schemaPath);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                // 3. Link cell A1 to the first <Name> element under <Data>/<Item>
                //    Use dynamic to avoid compile‑time binding issues if the method is unavailable in older versions.
                try
                {
                    dynamic cell = worksheet.Cells["A1"];
                    cell.SetXmlMap(xmlMap, "/Data/Item[1]/Name");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to set XML map on cell: " + ex.Message);
                    // Continue without mapping if not supported
                }

                // 4. Put a sample value into the linked cell
                worksheet.Cells["A1"].PutValue("SampleItemName");

                // 5. Export the workbook data to an XML file using the defined map.
                workbook.ExportXml(xmlMap.Name, outputXmlPath);

                Console.WriteLine("XML map created and cell linked (if supported) successfully.");
                Console.WriteLine($"Schema file: {schemaPath}");
                Console.WriteLine($"Output XML file: {outputXmlPath}");
                Console.WriteLine("Sample XML content:");
                if (File.Exists(outputXmlPath))
                {
                    Console.WriteLine(File.ReadAllText(outputXmlPath));
                }
                else
                {
                    Console.WriteLine("Output XML file was not created.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the XML map:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Clean up temporary schema file (keep the output XML for inspection)
                if (File.Exists(schemaPath))
                {
                    try { File.Delete(schemaPath); } catch { /* ignore cleanup errors */ }
                }
            }
        }
    }
}