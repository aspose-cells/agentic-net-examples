using System;
using System.IO;
using Aspose.Cells;

namespace ExportXmlWithIndentation
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output XML file
            const string outputPath = "ExportedData.xml";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate some sample data
                cells["A1"].PutValue("Name");
                cells["B1"].PutValue("Value");
                cells["A2"].PutValue("Item1");
                cells["B2"].PutValue(100);
                cells["A3"].PutValue("Item2");
                cells["B3"].PutValue(200);

                // 3. Define a simple XML schema that matches the data layout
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

                // 4. Add the XML map to the workbook
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                // 5. Export the XML using the map name and output path
                // ExportXml does not require additional options; the generated XML is formatted.
                workbook.ExportXml(xmlMap.Name, outputPath);

                Console.WriteLine($"XML exported successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during XML export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}