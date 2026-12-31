using System;
using System.Diagnostics;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Path to the output workbook
            const string outputPath = "BulkUpdate_NoXmlRefresh.xlsx";

            // Sample XML schema (simple schema for demonstration)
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

            // -----------------------------------------------------------------
            // 1. Create a new workbook and add a worksheet
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // -----------------------------------------------------------------
            // 2. Add the XML map to the workbook (required for the setting to have effect)
            // -----------------------------------------------------------------
            int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
            XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
            xmlMap.Name = "DataMap";

            // -----------------------------------------------------------------
            // 3. Perform bulk cell updates
            // -----------------------------------------------------------------
            const int totalRows = 200_000; // adjust as needed for testing
            Stopwatch sw = Stopwatch.StartNew();

            for (int row = 0; row < totalRows; row++)
            {
                // Column A – Name, Column B – Value
                sheet.Cells[row, 0].PutValue($"Item{row + 1}");
                sheet.Cells[row, 1].PutValue(row * 10);
            }

            sw.Stop();
            Console.WriteLine($"Bulk update of {totalRows} rows completed in {sw.Elapsed.TotalSeconds:F2} seconds.");

            // -----------------------------------------------------------------
            // 4. Save the workbook
            // -----------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}