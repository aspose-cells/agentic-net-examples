using System;
using System.Collections;
using Aspose.Cells;

namespace XmlMapQueryDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Prepare a sample XML string that contains a parent node with multiple child elements.
            // The XML includes a namespace to demonstrate handling of prefixed elements.
            string xmlContent = @"<?xml version='1.0' encoding='UTF-8'?>
                <ns:Root xmlns:ns='http://example.com/schema'>
                    <ns:Parent>
                        <ns:Item>Alpha</ns:Item>
                        <ns:Item>Beta</ns:Item>
                        <ns:Item>Gamma</ns:Item>
                        <ns:Detail>Detail1</ns:Detail>
                        <ns:Detail>Detail2</ns:Detail>
                    </ns:Parent>
                </ns:Root>";

            // Create a new workbook.
            Workbook workbook = new Workbook();

            // Import the XML into the first worksheet starting at cell A1.
            // This operation also creates an XmlMap automatically.
            workbook.ImportXml(xmlContent, "Sheet1", 0, 0);

            // Retrieve the first (and only) XmlMap that was created.
            if (workbook.Worksheets.XmlMaps.Count == 0)
            {
                Console.WriteLine("No XML maps were created during import.");
                return;
            }

            XmlMap xmlMap = workbook.Worksheets.XmlMaps[0];

            // Get a reference to the worksheet where the XML was imported.
            Worksheet worksheet = workbook.Worksheets[0];

            // Define a wildcard path that selects all child nodes under the <ns:Parent> element.
            // The asterisk (*) matches any element name at that level.
            // Note: The namespace prefix must match the one used in the XML.
            string wildcardPath = "/ns:Root/ns:Parent/*";

            // Query the worksheet for all cell areas that are mapped to the wildcard path.
            // XmlMapQuery returns an ArrayList of CellArea objects.
            ArrayList mappedAreas = worksheet.XmlMapQuery(wildcardPath, xmlMap);

            // Output the results.
            Console.WriteLine($"Wildcard query path: {wildcardPath}");
            Console.WriteLine($"Number of mapped cell areas found: {mappedAreas.Count}");

            foreach (object obj in mappedAreas)
            {
                if (obj is CellArea area)
                {
                    // The query may return multi‑cell ranges; iterate through each cell in the area.
                    for (int row = area.StartRow; row <= area.EndRow; row++)
                    {
                        for (int col = area.StartColumn; col <= area.EndColumn; col++)
                        {
                            Cell cell = worksheet.Cells[row, col];
                            string address = CellsHelper.CellIndexToName(row, col);
                            Console.WriteLine($"{address}: \"{cell.StringValue}\"");
                        }
                    }
                }
            }

            // Optionally, save the workbook to verify the imported data.
            string outputPath = "XmlMapQueryResult.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
    }
}