using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Paths to the XSD (schema) and XML (data) files.
        // Ensure these files exist in the same directory as the executable or provide full paths.
        string xsdPath = "sample.xsd";
        string xmlPath = "sample.xml";

        // Destination worksheet name and start cell for the import.
        string sheetName = "Sheet1";
        int startRow = 0;      // Zero‑based index (0 = first row)
        int startColumn = 0;   // Zero‑based index (0 = first column)

        // Verify that the required files are present.
        if (!File.Exists(xsdPath))
        {
            Console.WriteLine($"Error: XSD file not found at '{xsdPath}'.");
            return;
        }

        if (!File.Exists(xmlPath))
        {
            Console.WriteLine($"Error: XML file not found at '{xmlPath}'.");
            return;
        }

        try
        {
            // 1. Create a new workbook. A default worksheet is already added.
            Workbook workbook = new Workbook();

            // 2. Rename the default worksheet (optional) to the desired sheet name.
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = sheetName;

            // 3. Add an XML map to the workbook using the XSD schema file.
            //    The Add method returns the index of the newly added map.
            int mapIndex = workbook.Worksheets.XmlMaps.Add(xsdPath);
            XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

            Console.WriteLine($"XML map added successfully.");
            Console.WriteLine($"Map Name       : {xmlMap.Name}");
            Console.WriteLine($"Root Element   : {xmlMap.RootElementName}");

            // 4. Import the XML data into the worksheet using the map.
            //    ImportXml reads the XML file and populates the worksheet according to the map.
            workbook.ImportXml(xmlPath, sheetName, startRow, startColumn);
            Console.WriteLine("XML data imported into the worksheet.");

            // 5. (Optional) Export the data back to XML using the map to verify the mapping.
            string exportXmlPath = "exported.xml";
            workbook.ExportXml(xmlMap.Name, exportXmlPath);
            Console.WriteLine($"Exported XML using map to '{exportXmlPath}'.");

            // 6. Save the workbook to an Excel file.
            string outputWorkbookPath = "MappedWorkbook.xlsx";
            workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved as '{outputWorkbookPath}'.");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors.
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}