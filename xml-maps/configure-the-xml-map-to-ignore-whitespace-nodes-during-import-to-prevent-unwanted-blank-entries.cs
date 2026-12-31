using System;
using System.IO;
using System.Xml.Linq;
using Aspose.Cells;

namespace XmlMapIgnoreWhitespaceDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // XML schema (XSD) defining the map.
            string xmlSchema = @"
                <xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
                  <xs:element name='Products'>
                    <xs:complexType>
                      <xs:sequence>
                        <xs:element name='Product' maxOccurs='unbounded'>
                          <xs:complexType>
                            <xs:sequence>
                              <xs:element name='Name' type='xs:string'/>
                              <xs:element name='Price' type='xs:decimal'/>
                            </xs:sequence>
                          </xs:complexType>
                        </xs:element>
                      </xs:sequence>
                    </xs:complexType>
                  </xs:element>
                </xs:schema>";

            // Sample XML containing whitespace-only text nodes.
            string xmlData = @"
                <Products>
                    <Product>
                        <Name> Laptop </Name>
                        <Price> 999.99 </Price>
                    </Product>

                    <Product>
                        <Name> Phone </Name>
                        <Price> 699.99 </Price>
                    </Product>
                </Products>";

            // Create a new workbook.
            Workbook workbook = new Workbook();

            // Write the schema to a temporary XSD file (required by the Add method).
            string tempXsdPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xsd");
            try
            {
                File.WriteAllText(tempXsdPath, xmlSchema);
                if (!File.Exists(tempXsdPath))
                {
                    Console.WriteLine("Failed to create temporary XSD file.");
                    return;
                }

                // Add the XML map using the temporary XSD file.
                int mapIndex = workbook.Worksheets.XmlMaps.Add(tempXsdPath);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                // Parse XML with LINQ to XML (ignores insignificant whitespace by default).
                XDocument xDoc;
                try
                {
                    xDoc = XDocument.Parse(xmlData);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error parsing XML data: " + ex.Message);
                    return;
                }

                // Save the XDocument to a MemoryStream without formatting to eliminate extra whitespace nodes.
                using (MemoryStream xmlStream = new MemoryStream())
                {
                    xDoc.Save(xmlStream, System.Xml.Linq.SaveOptions.DisableFormatting);
                    xmlStream.Position = 0;

                    try
                    {
                        // Import XML data into the workbook (whitespace already trimmed).
                        workbook.ImportXml(xmlStream, "Sheet1", 0, 0);
                        Console.WriteLine("XML imported successfully with whitespace ignored.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("Error during XML import: " + ex.Message);
                    }
                }

                // Save the workbook.
                string outputPath = "XmlMapIgnoreWhitespaceResult.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error saving workbook: " + ex.Message);
                }
            }
            finally
            {
                // Clean up the temporary XSD file.
                if (File.Exists(tempXsdPath))
                {
                    try { File.Delete(tempXsdPath); } catch { /* ignore cleanup errors */ }
                }
            }
        }
    }
}