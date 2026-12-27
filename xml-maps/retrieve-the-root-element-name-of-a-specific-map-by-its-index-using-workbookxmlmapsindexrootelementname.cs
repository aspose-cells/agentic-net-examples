using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsXmlMapRootElementDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to a temporary XSD file that defines the XML schema.
            string tempXsdPath = Path.Combine(Path.GetTempPath(), "sample_schema.xsd");

            // Sample XML schema defining a root element named "Root".
            string xsdContent = @"<?xml version='1.0' encoding='utf-8'?>
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Root'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Item' type='xs:string' minOccurs='0' maxOccurs='unbounded'/>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

            try
            {
                // Write the schema to the temporary file.
                File.WriteAllText(tempXsdPath, xsdContent);

                // Create a new workbook (empty workbook is sufficient for adding XML maps).
                Workbook workbook = new Workbook();

                // Add the XML map using the temporary XSD file.
                // The Add method returns the index of the newly added map.
                int mapIndex = workbook.Worksheets.XmlMaps.Add(tempXsdPath);
                Console.WriteLine($"XML map added at index {mapIndex}.");

                // Retrieve the XmlMap object by index.
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                // Get the root element name of the map.
                string rootElementName = xmlMap.RootElementName;

                // Output the result.
                Console.WriteLine($"Root element name of map at index {mapIndex}: {rootElementName}");
            }
            catch (Exception ex)
            {
                // Any exception is reported to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up the temporary XSD file if it exists.
                if (File.Exists(tempXsdPath))
                {
                    try
                    {
                        File.Delete(tempXsdPath);
                    }
                    catch
                    {
                        // If deletion fails, we simply ignore it; the OS will clean up temp files eventually.
                    }
                }
            }
        }
    }
}