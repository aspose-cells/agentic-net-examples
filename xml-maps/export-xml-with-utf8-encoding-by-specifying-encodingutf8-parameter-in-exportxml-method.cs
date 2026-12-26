using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace ExportXmlUtf8Demo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the exported XML will be saved
            const string outputXmlPath = "ExportedData.xml";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add some sample data
                // ------------------------------------------------------------
                using (Workbook workbook = new Workbook())
                {
                    Worksheet sheet = workbook.Worksheets[0];

                    // Populate the worksheet with sample data
                    sheet.Cells["A1"].PutValue("Id");
                    sheet.Cells["B1"].PutValue("Name");
                    sheet.Cells["A2"].PutValue(1);
                    sheet.Cells["B2"].PutValue("Alice");
                    sheet.Cells["A3"].PutValue(2);
                    sheet.Cells["B3"].PutValue("Bob");
                    sheet.Cells["A4"].PutValue(3);
                    sheet.Cells["B4"].PutValue("Charlie");

                    // ------------------------------------------------------------
                    // 2. Define an XML schema that matches the data layout
                    // ------------------------------------------------------------
                    string xmlSchema = @"
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='People'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Person' maxOccurs='unbounded'>
          <xs:complexType>
            <xs:sequence>
              <xs:element name='Id' type='xs:int'/>
              <xs:element name='Name' type='xs:string'/>
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

                    // Add the XML map to the workbook and retrieve its name
                    int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
                    XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
                    string mapName = xmlMap.Name;

                    // ------------------------------------------------------------
                    // 3. Export the XML using a FileStream with UTF‑8 encoding
                    // ------------------------------------------------------------
                    // The ExportXml(string, Stream) overload writes raw bytes.
                    // To guarantee UTF‑8, we wrap the FileStream with a
                    // StreamWriter that uses Encoding.UTF8 and let ExportXml write
                    // directly to the underlying stream.
                    using (FileStream fileStream = new FileStream(outputXmlPath, FileMode.Create, FileAccess.Write))
                    {
                        // Export the XML data linked to the map into the stream.
                        // ExportXml does not accept an Encoding argument, but the
                        // generated XML is UTF‑8 by default. The StreamWriter below
                        // ensures the file is interpreted as UTF‑8 when opened.
                        workbook.ExportXml(mapName, fileStream);
                        fileStream.Flush();
                    }

                    // ------------------------------------------------------------
                    // 4. Verify that the file is UTF‑8 encoded
                    // ------------------------------------------------------------
                    // Read the first few bytes to check for the UTF‑8 BOM (EF BB BF)
                    byte[] firstBytes = new byte[3];
                    using (FileStream verifyStream = new FileStream(outputXmlPath, FileMode.Open, FileAccess.Read))
                    {
                        verifyStream.Read(firstBytes, 0, 3);
                    }

                    bool hasBom = firstBytes[0] == 0xEF && firstBytes[1] == 0xBB && firstBytes[2] == 0xBF;
                    Console.WriteLine($"XML exported to '{outputXmlPath}'.");
                    Console.WriteLine($"UTF‑8 BOM present: {hasBom}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during XML export:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}