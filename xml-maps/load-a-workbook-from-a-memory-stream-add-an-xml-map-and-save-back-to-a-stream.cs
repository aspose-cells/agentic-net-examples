using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsXmlMapDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Step 1: Create a simple workbook in memory
            Workbook sourceWorkbook = new Workbook();
            Worksheet sourceSheet = sourceWorkbook.Worksheets[0];

            // Populate some sample data that matches the XML schema we will add later
            sourceSheet.Cells["A1"].PutValue("Name");
            sourceSheet.Cells["B1"].PutValue("Value");
            sourceSheet.Cells["A2"].PutValue("Item1");
            sourceSheet.Cells["B2"].PutValue(100);
            sourceSheet.Cells["A3"].PutValue("Item2");
            sourceSheet.Cells["B3"].PutValue(200);

            // Step 2: Save the source workbook to a memory stream
            using (MemoryStream sourceStream = new MemoryStream())
            {
                sourceWorkbook.Save(sourceStream, SaveFormat.Xlsx);
                sourceStream.Position = 0; // Reset for reading

                // Step 3: Load a workbook from the memory stream
                Workbook workbook;
                try
                {
                    workbook = new Workbook(sourceStream);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook from stream: {ex.Message}");
                    return;
                }

                // Step 4: Define an XML schema (XSD) that maps to the data layout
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

                // Step 5: Add the XML map to the workbook
                int mapIndex;
                try
                {
                    // The Add method accepts the XSD content directly as a string
                    mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to add XML map: {ex.Message}");
                    return;
                }

                // Optional: give the map a friendly name
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
                xmlMap.Name = "SampleMap";

                // Step 6: Save the modified workbook back to a new memory stream
                using (MemoryStream outputStream = new MemoryStream())
                {
                    try
                    {
                        workbook.Save(outputStream, SaveFormat.Xlsx);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to save workbook to stream: {ex.Message}");
                        return;
                    }

                    // Demonstrate that the stream now contains data
                    Console.WriteLine($"Workbook saved to output stream. Size: {outputStream.Length} bytes.");

                    // If you need to use the stream further (e.g., send over network), it is ready here.
                    // For demonstration, we can write it to a file (optional, can be removed).
                    // File.WriteAllBytes("ResultWithXmlMap.xlsx", outputStream.ToArray());
                }
            }
        }
    }
}