using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

class Program
{
    static void Main()
    {
        const string outputPath = "ExportedWithCustomNamespace.xml";

        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and fill it with sample data
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header
            cells["A1"].PutValue("Name");
            cells["B1"].PutValue("Value");

            // Sample rows
            cells["A2"].PutValue("Item1");
            cells["B2"].PutValue(100);
            cells["A3"].PutValue("Item2");
            cells["B3"].PutValue(200);
            cells["A4"].PutValue("Item3");
            cells["B4"].PutValue(300);

            // -----------------------------------------------------------------
            // 2. Define an XML schema that uses a custom namespace
            // -----------------------------------------------------------------
            string xmlSchema = @"
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'
           xmlns:ex='http://example.com/ns'
           targetNamespace='http://example.com/ns'
           elementFormDefault='qualified'>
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

            // -----------------------------------------------------------------
            // 3. Add the XML map to the workbook
            // -----------------------------------------------------------------
            int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
            XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
            xmlMap.Name = "CustomNamespaceMap";

            // -----------------------------------------------------------------
            // 4. Export the XML using the map name
            // -----------------------------------------------------------------
            // Ensure the directory for the output file exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Export XML linked to the defined map
            workbook.ExportXml(xmlMap.Name, outputPath);
            Console.WriteLine($"XML exported successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error during XML export: " + ex.Message);
        }
    }
}