using System;
using Aspose.Cells;

namespace XmlMapLinkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // 2. Define a simple XML schema (XSD) that will be used to create an XmlMap.
                //    The schema describes a root element <Data> containing multiple <Item> elements,
                //    each with <Name> (string) and <Value> (integer) child elements.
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

                // 3. Add the XML map to the workbook's collection.
                //    The Add method returns the index of the newly added map.
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
                xmlMap.Name = "DataMap";

                // 4. Populate the worksheet with sample data that matches the schema.
                worksheet.Cells["A2"].PutValue("Item1");
                worksheet.Cells["B2"].PutValue(100);
                worksheet.Cells["A3"].PutValue("Item2");
                worksheet.Cells["B3"].PutValue(200);
                worksheet.Cells["A4"].PutValue("Item3");
                worksheet.Cells["B4"].PutValue(300);
                worksheet.Cells["A5"].PutValue("Item4");
                worksheet.Cells["B5"].PutValue(400);
                worksheet.Cells["A6"].PutValue("Item5");
                worksheet.Cells["B6"].PutValue(500);

                // 5. Export the data to an XML file using the map name.
                string outputXmlPath = "ExportedData.xml";
                workbook.ExportXml(xmlMap.Name, outputXmlPath);
                Console.WriteLine($"XML exported successfully to '{outputXmlPath}'.");

                // 6. Save the workbook so the result can be inspected in Excel if desired.
                string outputXlsxPath = "LinkedWorkbook.xlsx";
                workbook.Save(outputXlsxPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputXlsxPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception is written to the console – we never hide failures.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}