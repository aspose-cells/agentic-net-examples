using System;
using System.Drawing;
using Aspose.Cells;

namespace XmlMapBackgroundFormatting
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
        <ns1:Item>Value3</ns1:Item>
    </ns1:Data>
</ns1:Root>";

                // 3. Import the XML into the worksheet.
                // This creates an XML map and links cells to the XML elements.
                // The data will be placed starting at cell A1 (row 0, column 0).
                workbook.ImportXml(xml, "Sheet1", 0, 0);

                // 4. Retrieve the XML map that was just created.
                if (workbook.Worksheets.XmlMaps.Count == 0)
                {
                    Console.WriteLine("No XML maps were created after ImportXml.");
                    return;
                }
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[0];

                // 5. Define the XML element path we want to query.
                // The path must include the namespace prefix as defined in the XML.
                string path = "/ns1:Root/ns1:Data/ns1:Item";

                // 6. Query the worksheet for all cell areas mapped to the specified path.
                // Use the modern API GetAreasOfXmlMapQuery (preferred over the obsolete XmlMapQuery).
                CellArea[] mappedAreas = worksheet.GetAreasOfXmlMapQuery(path, xmlMap);

                if (mappedAreas == null || mappedAreas.Length == 0)
                {
                    Console.WriteLine($"No cells are mapped to the path '{path}'.");
                }
                else
                {
                    Console.WriteLine($"Found {mappedAreas.Length} mapped area(s) for path '{path}'. Applying background color...");

                    // 7. Apply background color formatting to each cell in the mapped areas.
                    foreach (CellArea area in mappedAreas)
                    {
                        for (int row = area.StartRow; row <= area.EndRow; row++)
                        {
                            for (int col = area.StartColumn; col <= area.EndColumn; col++)
                            {
                                Cell cell = worksheet.Cells[row, col];
                                Style style = cell.GetStyle();

                                // Set a solid fill with the desired background color.
                                style.ForegroundColor = Color.Yellow;
                                style.Pattern = BackgroundType.Solid;

                                cell.SetStyle(style);
                            }
                        }
                    }

                    Console.WriteLine("Background color applied to all mapped cells.");
                }

                // 8. Save the workbook to verify the result.
                string outputPath = "MappedCellsFormatted.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}