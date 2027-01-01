using System;
using Aspose.Cells;

namespace XmlMapRootElementDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Sample XML that defines a simple map.
                // The root element in this XML is <root>.
                string xmlMapContent = @"<root>
                                            <item>
                                                <Name>Item1</Name>
                                                <Value>100</Value>
                                            </item>
                                            <item>
                                                <Name>Item2</Name>
                                                <Value>200</Value>
                                            </item>
                                         </root>";

                // Add the XML map to the workbook.
                // The Add method returns the index of the newly added map.
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlMapContent);

                // Retrieve the first (and only) XmlMap from the collection.
                XmlMap firstMap = workbook.Worksheets.XmlMaps[mapIndex];

                // Get the root element name using the RootElementName property.
                string rootElementName = firstMap.RootElementName;

                // Output the result.
                Console.WriteLine("Root element name of the first XML map: " + rootElementName);
            }
            catch (Exception ex)
            {
                // Any exception (e.g., invalid XML, missing Aspose.Cells license) will be reported here.
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}