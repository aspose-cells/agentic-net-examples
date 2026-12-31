using System;
using System.IO;
using Aspose.Cells;

namespace XmlMapNamespacePrefixDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary files (in the same folder as the executable)
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string xsdPath = Path.Combine(baseDir, "sample.xsd");
            string xmlPath = Path.Combine(baseDir, "sample.xml");
            string outputPath = Path.Combine(baseDir, "Result.xlsx");

            // -----------------------------------------------------------------
            // 1. Prepare a sample XSD that defines a namespace and an element.
            // -----------------------------------------------------------------
            string xsdContent = @"<?xml version='1.0' encoding='utf-8'?>
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'
           targetNamespace='http://example.com/ns'
           xmlns='http://example.com/ns'
           elementFormDefault='qualified'>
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

            // Write XSD to disk
            try
            {
                File.WriteAllText(xsdPath, xsdContent);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write XSD file: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Prepare a sample XML that uses the namespace with a prefix.
            // -----------------------------------------------------------------
            string xmlContent = @"<?xml version='1.0' encoding='utf-8'?>
<ns:Root xmlns:ns='http://example.com/ns'>
  <ns:Item>
    <ns:Name>Apple</ns:Name>
    <ns:Value>10</ns:Value>
  </ns:Item>
  <ns:Item>
    <ns:Name>Banana</ns:Name>
    <ns:Value>20</ns:Value>
  </ns:Item>
</ns:Root>";

            // Write XML to disk
            try
            {
                File.WriteAllText(xmlPath, xmlContent);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write XML file: {ex.Message}");
                return;
            }

            try
            {
                // -------------------------------------------------------------
                // 3. Create a new workbook and add the XML map from the XSD file.
                // -------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Add the XML map – the Add method expects a path to an XSD file.
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xsdPath);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                // -------------------------------------------------------------
                // 4. Import the XML data into the worksheet using the map.
                // -------------------------------------------------------------
                // ImportXml will automatically use the map that matches the root element.
                workbook.ImportXml(xmlPath, workbook.Worksheets[0].Name, 0, 0);

                // -------------------------------------------------------------
                // 5. Save the workbook to verify that the data was imported correctly.
                // -------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine("XML data imported successfully.");
                Console.WriteLine($"Workbook saved to: {outputPath}");
                Console.WriteLine($"XML Map Name: {xmlMap.Name}");
                Console.WriteLine($"Root Element: {xmlMap.RootElementName}");
                // Note: The NamespacePrefix property is not available in this SDK version.
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Clean up temporary files (optional)
                if (File.Exists(xsdPath))
                {
                    try { File.Delete(xsdPath); } catch { /* ignore */ }
                }

                if (File.Exists(xmlPath))
                {
                    try { File.Delete(xmlPath); } catch { /* ignore */ }
                }
            }
        }
    }
}