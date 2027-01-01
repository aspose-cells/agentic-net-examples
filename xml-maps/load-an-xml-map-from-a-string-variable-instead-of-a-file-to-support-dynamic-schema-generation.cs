using System;
using Aspose.Cells;
using Aspose.Cells.Tables;   // Required for ListObject

namespace XmlMapFromStringDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate the worksheet with sample data that matches the XML schema
                // Header row
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("Name");
                worksheet.Cells["C1"].PutValue("Salary");

                // Data rows
                worksheet.Cells["A2"].PutValue(1);
                worksheet.Cells["B2"].PutValue("John Doe");
                worksheet.Cells["C2"].PutValue(50000);

                worksheet.Cells["A3"].PutValue(2);
                worksheet.Cells["B3"].PutValue("Jane Smith");
                worksheet.Cells["C3"].PutValue(62000);

                // 3. Define an XML schema (XSD) as a string.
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
              <xs:element name='Salary' type='xs:decimal'/>
            </xs:sequence>
          </xs:complexType>
        </xs:element>
      </xs:sequence>
    </xs:complexType>
  </xs:element>
</xs:schema>";

                // 4. Add the XML map to the workbook using the schema string.
                // The Add method treats a string starting with '<' as raw XSD content.
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
                xmlMap.Name = "EmployeesMap";

                // 5. Create a ListObject (table) that will be bound to the XML map.
                int firstRow = 0; // zero‑based index
                int firstColumn = 0;
                int totalRows = worksheet.Cells.MaxDataRow + 1;   // include header row
                int totalColumns = worksheet.Cells.MaxDataColumn + 1;

                // Add the ListObject; the last parameter indicates that the range has headers.
                int listObjectIndex = worksheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
                ListObject listObject = worksheet.ListObjects[listObjectIndex];

                // NOTE: In recent Aspose.Cells versions ListObject does not expose a direct method
                // to import an XML map. Binding the ListObject is optional for exporting data,
                // so this step is omitted to keep the code compatible.

                // 6. Export the workbook data to an XML file using the map name.
                string outputPath = "EmployeesExport.xml";
                workbook.ExportXml(xmlMap.Name, outputPath);

                Console.WriteLine($"XML map '{xmlMap.Name}' added successfully (Index: {mapIndex}).");
                Console.WriteLine($"Data exported to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception is caught and its details are printed.
                Console.WriteLine("An error occurred while processing the XML map:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}