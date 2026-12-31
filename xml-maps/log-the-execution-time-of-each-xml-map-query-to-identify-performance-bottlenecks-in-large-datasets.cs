using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using Aspose.Cells;

namespace XmlMapQueryPerformance
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputWorkbookPath = "XmlMapPerformanceDemo.xlsx";

            // XML schema (XSD) defining the structure of the XML data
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
                              <xs:element name='Category' type='xs:string'/>
                            </xs:sequence>
                          </xs:complexType>
                        </xs:element>
                      </xs:sequence>
                    </xs:complexType>
                  </xs:element>
                </xs:schema>";

            // Generate a large XML string (10,000 items)
            string xmlData = GenerateLargeXml(10000);

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Add the XML map to the workbook (use overload that accepts only the schema string)
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
                xmlMap.Name = "DemoMap";

                // Import the XML data into the first worksheet (starting at cell A1)
                workbook.ImportXml(xmlData, "Sheet1", 0, 0);

                Worksheet worksheet = workbook.Worksheets[0];

                // Paths to query within the XML map
                var queryPaths = new List<string>
                {
                    "/Data/Item/Name",
                    "/Data/Item/Value",
                    "/Data/Item/Category"
                };

                Console.WriteLine("Starting XML map query performance measurement...");
                Console.WriteLine($"Total items in XML: {CountItemsInXml(xmlData)}");
                Console.WriteLine();

                // Measure execution time for each query
                foreach (string path in queryPaths)
                {
                    Stopwatch sw = Stopwatch.StartNew();

                    // Query the map – returns an array of CellArea objects
                    CellArea[] areas = worksheet.GetAreasOfXmlMapQuery(path, xmlMap);

                    sw.Stop();

                    Console.WriteLine($"Path: {path}");
                    Console.WriteLine($"  Areas returned: {areas?.Length ?? 0}");
                    Console.WriteLine($"  Execution time: {sw.ElapsedMilliseconds} ms");
                    Console.WriteLine();

                    // Demonstrate accessing the first area (if any)
                    if (areas != null && areas.Length > 0)
                    {
                        CellArea first = areas[0];
                        Console.WriteLine($"  First area - StartRow: {first.StartRow}, StartColumn: {first.StartColumn}");
                        Console.WriteLine($"  First cell value: {worksheet.Cells[first.StartRow, first.StartColumn].StringValue}");
                        Console.WriteLine();
                    }
                }

                // Save the workbook (optional)
                try
                {
                    workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputWorkbookPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
            }

            Console.WriteLine("Performance measurement completed.");
        }

        /// <summary>
        /// Generates a large XML string containing the specified number of &lt;Item&gt; elements.
        /// Each item has Name, Value, and Category sub‑elements.
        /// </summary>
        private static string GenerateLargeXml(int itemCount)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine(@"<?xml version='1.0' encoding='UTF-8'?>");
            sb.AppendLine("<Data>");

            for (int i = 1; i <= itemCount; i++)
            {
                sb.AppendLine("  <Item>");
                sb.AppendLine($"    <Name>Item{i}</Name>");
                sb.AppendLine($"    <Value>{i * 10}</Value>");
                sb.AppendLine($"    <Category>{(i % 5 == 0 ? "CategoryA" : "CategoryB")}</Category>");
                sb.AppendLine("  </Item>");
            }

            sb.AppendLine("</Data>");
            return sb.ToString();
        }

        /// <summary>
        /// Counts the number of &lt;Item&gt; elements in the generated XML.
        /// Used only for logging purposes.
        /// </summary>
        private static int CountItemsInXml(string xml)
        {
            int count = 0;
            int index = 0;
            while ((index = xml.IndexOf("<Item>", index, StringComparison.Ordinal)) != -1)
            {
                count++;
                index += "<Item>".Length;
            }
            return count;
        }
    }
}