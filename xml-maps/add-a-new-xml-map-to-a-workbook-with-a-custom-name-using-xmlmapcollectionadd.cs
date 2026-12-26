using System;
using System.IO;
using Aspose.Cells;

namespace XmlMapAddExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define file names
            string xsdFileName = "sample.xsd";
            string outputWorkbook = "XmlMapCustomName.xlsx";

            try
            {
                // Ensure any previous files are removed
                if (File.Exists(xsdFileName))
                    File.Delete(xsdFileName);
                if (File.Exists(outputWorkbook))
                    File.Delete(outputWorkbook);

                // Create a simple XSD schema file on disk
                string xsdContent = @"<?xml version=""1.0"" encoding=""utf-8""?>
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Root'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Item' maxOccurs='unbounded'>
          <xs:complexType>
            <xs:sequence>
              <xs:element name='Name' type='xs:string' />
              <xs:element name='Value' type='xs:int' />
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";
                File.WriteAllText(xsdFileName, xsdContent);

                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the XmlMapCollection from the workbook
                XmlMapCollection xmlMaps = workbook.Worksheets.XmlMaps;

                // Add the XSD file as an XML map; Add returns the index of the new map
                int mapIndex = xmlMaps.Add(xsdFileName);

                // Retrieve the newly added XmlMap using the indexer
                XmlMap xmlMap = xmlMaps[mapIndex];

                // Assign a custom name to the XmlMap
                string customMapName = "MyCustomMap";
                xmlMap.Name = customMapName;

                // Output confirmation to console
                Console.WriteLine($"XML map added with index {mapIndex} and custom name \"{xmlMap.Name}\".");

                // Optionally, you could export data using the map here.
                // For demonstration, just save the workbook.
                workbook.Save(outputWorkbook, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as \"{outputWorkbook}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
            finally
            {
                // Clean up the temporary XSD file
                try
                {
                    if (File.Exists(xsdFileName))
                        File.Delete(xsdFileName);
                }
                catch
                {
                    // Suppress any cleanup errors
                }
            }
        }
    }
}