using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;

namespace XmlMapPreserveWhitespaceDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Sample XML schema (XSD) used to create the XmlMap.
                string xmlSchema = @"
                    <xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
                        <xs:element name='Root'>
                            <xs:complexType>
                                <xs:sequence>
                                    <xs:element name='Item' maxOccurs='unbounded'>
                                        <xs:complexType>
                                            <xs:sequence>
                                                <xs:element name='Name' type='xs:string'/>
                                                <xs:element name='Value' type='xs:string'/>
                                            </xs:sequence>
                                        </xs:complexType>
                                    </xs:element>
                                </xs:sequence>
                            </xs:complexType>
                        </xs:element>
                    </xs:schema>";

                // Create a new workbook – this will hold the XmlMap.
                Workbook workbook = new Workbook();

                // Add the XML map to the workbook using the schema string.
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                // Attempt to set the PreserveWhitespace property via reflection.
                const string preserveWhitespacePropName = "PreserveWhitespace";
                PropertyInfo preserveWhitespaceProp = typeof(XmlMap).GetProperty(
                    preserveWhitespacePropName,
                    BindingFlags.Public | BindingFlags.Instance);

                if (preserveWhitespaceProp != null && preserveWhitespaceProp.CanWrite)
                {
                    preserveWhitespaceProp.SetValue(xmlMap, true);
                    Console.WriteLine($"Property '{preserveWhitespacePropName}' found on XmlMap and set to true.");
                }
                else
                {
                    Console.WriteLine($"Property '{preserveWhitespacePropName}' does not exist on XmlMap in this version of Aspose.Cells.");
                    Console.WriteLine("Whitespace preservation will rely on default behavior of the library.");
                }

                // Sample XML document containing formatting spaces.
                string sampleXml = @"
                    <Root>
                        <Item>
                            <Name>   Item One   </Name>
                            <Value>   100   </Value>
                        </Item>
                        <Item>
                            <Name>   Item Two   </Name>
                            <Value>   200   </Value>
                        </Item>
                    </Root>";

                // Save the sample XML to a temporary file.
                string tempXmlPath = Path.Combine(Path.GetTempPath(), "sample.xml");
                File.WriteAllText(tempXmlPath, sampleXml);

                // Ensure the temporary file exists before importing.
                if (File.Exists(tempXmlPath))
                {
                    // Import the XML data into the first worksheet (starting at cell A1).
                    string sheetName = workbook.Worksheets[0].Name;
                    workbook.ImportXml(tempXmlPath, sheetName, 0, 0);
                }
                else
                {
                    Console.WriteLine("Temporary XML file was not created.");
                }

                // Export the workbook back to XML to verify whitespace preservation.
                string exportPath = "ExportedWithWhitespace.xml";
                workbook.ExportXml(xmlMap.Name, exportPath);
                Console.WriteLine($"XML exported to '{exportPath}'.");
                Console.WriteLine("Open the file to verify that leading/trailing spaces inside <Name> and <Value> elements are retained.");

                // Clean up the temporary XML file.
                if (File.Exists(tempXmlPath))
                {
                    File.Delete(tempXmlPath);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}