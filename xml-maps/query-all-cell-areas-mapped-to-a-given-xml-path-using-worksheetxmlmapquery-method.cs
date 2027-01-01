using System;
using System.Collections;
using Aspose.Cells;

namespace XmlMapQueryDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Define a sample XML with a namespace.
                string xml = @"<?xml version='1.0' encoding='UTF-8'?>
<ns1:Root xmlns:ns1='http://example.com'>
    <ns1:Data>
        <ns1:Item>Value1</ns1:Item>
        <ns1:Item>Value2</ns1:Item>
    </ns1:Data>
</ns1:Root>";

                // 3. Import the XML into the worksheet.
                // This creates an XmlMap automatically and fills the cells with the XML data.
                workbook.ImportXml(xml, "Sheet1", 0, 0);

                // 4. Retrieve the XmlMap that was created.
                if (workbook.Worksheets.XmlMaps.Count == 0)
                {
                    Console.WriteLine("No XmlMap was created during ImportXml.");
                    return;
                }

                XmlMap xmlMap = workbook.Worksheets.XmlMaps[0];

                // 5. Define the XML element path we want to query.
                // Note: Use the same namespace prefix as defined in the XML.
                string path = "/ns1:Root/ns1:Data/ns1:Item";

                // 6. Use the obsolete XmlMapQuery method (returns ArrayList of CellArea).
                Console.WriteLine("=== Using Worksheet.XmlMapQuery (obsolete) ===");
                ArrayList legacyAreas = worksheet.XmlMapQuery(path, xmlMap);

                if (legacyAreas.Count == 0)
                {
                    Console.WriteLine("XmlMapQuery returned no mapped cell areas.");
                }
                else
                {
                    foreach (CellArea area in legacyAreas)
                    {
                        // The query returns a CellArea for each mapped cell.
                        // For this simple XML each Item maps to a single cell.
                        Console.WriteLine($"Mapped Area: Row {area.StartRow}, Column {area.StartColumn}");
                        Console.WriteLine($"Cell Address: {CellsHelper.CellIndexToName(area.StartRow, area.StartColumn)}");
                        Console.WriteLine($"Cell Value: {worksheet.Cells[area.StartRow, area.StartColumn].StringValue}");
                    }
                }

                // 7. Use the recommended GetAreasOfXmlMapQuery method (returns CellArea[]).
                Console.WriteLine("\n=== Using Worksheet.GetAreasOfXmlMapQuery (recommended) ===");
                CellArea[] modernAreas = worksheet.GetAreasOfXmlMapQuery(path, xmlMap);

                if (modernAreas.Length == 0)
                {
                    Console.WriteLine("GetAreasOfXmlMapQuery returned no mapped cell areas.");
                }
                else
                {
                    foreach (CellArea area in modernAreas)
                    {
                        Console.WriteLine($"Mapped Area: Row {area.StartRow}, Column {area.StartColumn}");
                        Console.WriteLine($"Cell Address: {CellsHelper.CellIndexToName(area.StartRow, area.StartColumn)}");
                        Console.WriteLine($"Cell Value: {worksheet.Cells[area.StartRow, area.StartColumn].StringValue}");
                    }
                }

                // 8. Save the workbook (optional, just to verify the import succeeded).
                string outputPath = "XmlMapQueryResult.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}