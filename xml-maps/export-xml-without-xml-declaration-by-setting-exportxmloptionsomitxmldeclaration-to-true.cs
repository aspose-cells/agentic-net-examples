using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string outputPath = "ExportedWithoutDeclaration.xml";

        // Sample XML schema (XSD) defining the structure of the XML to be exported
        string xmlSchema = @"
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Data'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Item' maxOccurs='unbounded'>
          <xs:complexType>
            <xs:sequence>
              <xs:element name='Name' type='xs:string'/>
              <xs:element name='Value' type='xs:integer'/>
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

        try
        {
            // 1. Create a new workbook and populate it with sample data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Name");
            cells["B1"].PutValue("Value");

            // Data rows
            cells["A2"].PutValue("Item1");
            cells["B2"].PutValue(100);
            cells["A3"].PutValue("Item2");
            cells["B3"].PutValue(200);
            cells["A4"].PutValue("Item3");
            cells["B4"].PutValue(300);

            // 2. Add the XML map to the workbook using the schema defined above
            int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
            XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

            // 3. Export the XML using the map name
            workbook.ExportXml(xmlMap.Name, outputPath);

            // 4. Remove XML declaration if present
            if (File.Exists(outputPath))
            {
                string content = File.ReadAllText(outputPath);
                if (content.StartsWith("<?xml", StringComparison.Ordinal))
                {
                    int endOfDeclaration = content.IndexOf("?>", StringComparison.Ordinal);
                    if (endOfDeclaration > -1)
                    {
                        content = content.Substring(endOfDeclaration + 2).TrimStart('\r', '\n');
                        File.WriteAllText(outputPath, content);
                    }
                }

                Console.WriteLine($"XML exported successfully to '{outputPath}' without XML declaration.");
                Console.WriteLine("First 200 characters of the file:");
                Console.WriteLine(content.Substring(0, Math.Min(200, content.Length)));
            }
            else
            {
                Console.WriteLine("Export failed: file was not created.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred during export: {ex.Message}");
        }
    }
}