using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace ExportWorksheetToXml
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and fill it with sample data of various types
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("BirthDate");
                cells["D1"].PutValue("Salary");

                // Sample rows
                cells["A2"].PutValue(1);
                cells["B2"].PutValue("John Doe");
                cells["C2"].PutValue(new DateTime(1990, 5, 23));
                cells["D2"].PutValue(55000.75);

                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Jane Smith");
                cells["C3"].PutValue(new DateTime(1985, 11, 12));
                cells["D3"].PutValue(72000.00);

                // Apply formatting (to demonstrate that formatting is kept in the XML map)
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Number = 14; // Short date format
                cells["C2"].SetStyle(dateStyle);
                cells["C3"].SetStyle(dateStyle);

                Style currencyStyle = workbook.CreateStyle();
                currencyStyle.Number = 164; // Currency format
                cells["D2"].SetStyle(currencyStyle);
                cells["D3"].SetStyle(currencyStyle);

                // -----------------------------------------------------------------
                // 2. Define an XML schema that matches the worksheet structure.
                // -----------------------------------------------------------------
                string xmlSchema = @"
<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
  <xs:element name='Employees'>
    <xs:complexType>
      <xs:sequence>
        <xs:element name='Employee' maxOccurs='unbounded'>
          <xs:complexType>
            <xs:sequence>
              <xs:element name='ID' type='xs:int'/>
              <xs:element name='Name' type='xs:string'/>
              <xs:element name='BirthDate' type='xs:date'/>
              <xs:element name='Salary' type='xs:decimal'/>
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

                // -----------------------------------------------------------------
                // 3. Add the XML map to the workbook.
                //    The map links the worksheet range to the XML schema.
                // -----------------------------------------------------------------
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                // NOTE: XmlMap.DataBinding is read‑only and cannot be set manually.
                // The map will use the range defined during export.

                // -----------------------------------------------------------------
                // 4. Export the worksheet data to an XML file using the map.
                // -----------------------------------------------------------------
                string outputXmlPath = "Employees.xml";

                // Ensure the output directory exists (if a directory part is present)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputXmlPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Export using the map name
                workbook.ExportXml(xmlMap.Name, outputXmlPath);
                Console.WriteLine($"Worksheet exported successfully to '{outputXmlPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}