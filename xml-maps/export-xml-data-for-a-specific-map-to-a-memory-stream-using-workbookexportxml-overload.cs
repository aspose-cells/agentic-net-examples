using System;
using System.IO;
using Aspose.Cells;

namespace ExportXmlToMemoryStreamDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Sample XML data that will be imported into the workbook.
            // The XML structure is simple and does not require an external XSD file.
            string xmlData = @"
<Products>
    <Product>
        <Id>1</Id>
        <Name>Alice</Name>
    </Product>
    <Product>
        <Id>2</Id>
        <Name>Bob</Name>
    </Product>
</Products>";

            // Convert the XML string into a MemoryStream for ImportXml.
            using (MemoryStream importStream = new MemoryStream())
            {
                using (StreamWriter writer = new StreamWriter(importStream))
                {
                    writer.Write(xmlData);
                    writer.Flush();
                    // Reset the position so ImportXml can read from the beginning.
                    importStream.Position = 0;
                }

                try
                {
                    // Create a new workbook (empty) and import the XML data.
                    Workbook workbook = new Workbook();

                    // Import the XML data into the first worksheet starting at cell A1.
                    // This operation also creates an XmlMap inside the workbook.
                    workbook.ImportXml(importStream, "Sheet1", 0, 0);

                    // Verify that an XmlMap was created.
                    if (workbook.Worksheets.XmlMaps.Count == 0)
                    {
                        Console.WriteLine("No XmlMap was created after ImportXml. Exiting.");
                        return;
                    }

                    // Retrieve the name of the first (and only) XmlMap.
                    string mapName = workbook.Worksheets.XmlMaps[0].Name;
                    Console.WriteLine($"XmlMap detected with name: {mapName}");

                    // Export the XML data linked to the map into a MemoryStream.
                    using (MemoryStream exportStream = new MemoryStream())
                    {
                        // Use the overload ExportXml(string mapName, Stream stream).
                        workbook.ExportXml(mapName, exportStream);

                        // Reset the stream position to read the exported XML.
                        exportStream.Position = 0;
                        using (StreamReader reader = new StreamReader(exportStream))
                        {
                            string exportedXml = reader.ReadToEnd();
                            Console.WriteLine("\n--- Exported XML ---");
                            Console.WriteLine(exportedXml);
                        }
                    }

                    // Optional: Save the workbook to a file for visual verification.
                    string workbookPath = "ExportXmlDemo.xlsx";
                    workbook.Save(workbookPath, SaveFormat.Xlsx);
                    Console.WriteLine($"\nWorkbook saved to '{workbookPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"An error occurred: {ex.Message}");
                }
            }
        }
    }
}