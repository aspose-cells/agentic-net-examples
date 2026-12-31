using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Add a new worksheet and give it a friendly name
        int newSheetIndex = workbook.Worksheets.Add();
        Worksheet worksheet = workbook.Worksheets[newSheetIndex];
        worksheet.Name = "Data";

        // --------------------------------------------------------------------
        // 1. Prepare an XSD schema that will be used to define the XML map.
        // --------------------------------------------------------------------
        string xsdContent = @"<?xml version='1.0' encoding='utf-8'?>
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Root'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Item' maxOccurs='unbounded'>
          <xs:complexType>
            <xs:sequence>
              <xs:element name='Name' type='xs:string'/>
              <xs:element name='Value' type='xs:int'/>
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

        // Write the XSD to a temporary file so Aspose.Cells can load it from a path.
        string tempXsdPath = Path.Combine(Path.GetTempPath(), "sample.xsd");
        File.WriteAllText(tempXsdPath, xsdContent);

        try
        {
            // --------------------------------------------------------------
            // 2. Add the XML map to the workbook using the XSD file path.
            // --------------------------------------------------------------
            int mapIndex = workbook.Worksheets.XmlMaps.Add(tempXsdPath);
            XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
            xmlMap.Name = "SampleMap";

            Console.WriteLine($"XML map added: Name = '{xmlMap.Name}', Root element = '{xmlMap.RootElementName}'");

            // --------------------------------------------------------------
            // 3. (Optional) Demonstrate importing XML data using the map.
            // --------------------------------------------------------------
            string sampleXml = @"<Root>
  <Item><Name>Item1</Name><Value>10</Value></Item>
  <Item><Name>Item2</Name><Value>20</Value></Item>
</Root>";

            string tempXmlPath = Path.Combine(Path.GetTempPath(), "sample.xml");
            File.WriteAllText(tempXmlPath, sampleXml);

            // Import the XML data into the worksheet starting at cell A1.
            workbook.ImportXml(tempXmlPath, worksheet.Name, 0, 0);

            // --------------------------------------------------------------
            // 4. Save the workbook to disk.
            // --------------------------------------------------------------
            string outputPath = "XmlMapDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to: {Path.GetFullPath(outputPath)}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
        finally
        {
            // Clean up temporary files.
            if (File.Exists(tempXsdPath))
                File.Delete(tempXsdPath);
        }
    }
}