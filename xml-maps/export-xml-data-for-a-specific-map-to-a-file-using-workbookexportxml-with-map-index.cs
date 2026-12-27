using System;
using System.IO;
using Aspose.Cells;

namespace ExportXmlMapDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary schema and XML files
            string tempSchemaPath = Path.Combine(Path.GetTempPath(), "tempSchema.xsd");
            string tempXmlPath = Path.Combine(Path.GetTempPath(), "tempData.xml");
            string exportPath = Path.Combine(Directory.GetCurrentDirectory(), "ExportedData.xml");

            // Sample XML schema (XSD) defining a simple data structure
            string xmlSchema = @"
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Products'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Product' maxOccurs='unbounded'>
          <xs:complexType>
            <xs:sequence>
              <xs:element name='Id' type='xs:int'/>
              <xs:element name='Name' type='xs:string'/>
              <xs:element name='Price' type='xs:decimal'/>
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

            // Sample XML data that conforms to the above schema
            string xmlData = @"
<Products>
  <Product>
    <Id>1</Id>
    <Name>Apple</Name>
    <Price>0.99</Price>
  </Product>
  <Product>
    <Id>2</Id>
    <Name>Banana</Name>
    <Price>0.59</Price>
  </Product>
</Products>";

            try
            {
                // Write schema and XML data to temporary files
                File.WriteAllText(tempSchemaPath, xmlSchema);
                File.WriteAllText(tempXmlPath, xmlData);

                // Create a new workbook (empty)
                Workbook workbook = new Workbook();

                // Add the XML map to the workbook using the schema file
                int mapIndex = workbook.Worksheets.XmlMaps.Add(tempSchemaPath);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
                Console.WriteLine($"Added XmlMap with name: {xmlMap.Name}");

                // Import the XML data into the first worksheet (Sheet1) starting at cell A1 (row 0, column 0)
                workbook.ImportXml(tempXmlPath, "Sheet1", 0, 0);
                Console.WriteLine("XML data imported into worksheet.");

                // Export the XML data linked by the specific map to a file
                workbook.ExportXml(xmlMap.Name, exportPath);
                Console.WriteLine($"XML exported successfully to: {exportPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up temporary files
                try
                {
                    if (File.Exists(tempSchemaPath))
                        File.Delete(tempSchemaPath);
                    if (File.Exists(tempXmlPath))
                        File.Delete(tempXmlPath);
                }
                catch (Exception cleanupEx)
                {
                    Console.WriteLine($"Failed to delete temporary files: {cleanupEx.Message}");
                }
            }
        }
    }
}