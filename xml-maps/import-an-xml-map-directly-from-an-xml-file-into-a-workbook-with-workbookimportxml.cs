using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Define file names (in the same directory as the executable)
        string xmlFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sample.xml");
        string outputWorkbookPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "ImportedXmlWorkbook.xlsx");

        // Ensure any previous files are removed to avoid confusion
        if (File.Exists(xmlFilePath))
            File.Delete(xmlFilePath);
        if (File.Exists(outputWorkbookPath))
            File.Delete(outputWorkbookPath);

        // 1. Create a simple XML file that will be imported.
        // The XML structure does not need to match any existing schema; ImportXml will create an XML map automatically.
        string xmlContent = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<Products>
    <Product>
        <Name>Laptop</Name>
        <Price>999.99</Price>
    </Product>
    <Product>
        <Name>Phone</Name>
        <Price>699.99</Price>
    </Product>
    <Product>
        <Name>Tablet</Name>
        <Price>399.99</Price>
    </Product>
</Products>";

        try
        {
            File.WriteAllText(xmlFilePath, xmlContent);
            Console.WriteLine($"XML file created at: {xmlFilePath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to write XML file: {ex.Message}");
            return;
        }

        // 2. Create a new workbook.
        Workbook workbook = new Workbook();

        // 3. Import the XML file into the workbook.
        // Parameters:
        //   url       -> path to the XML file
        //   sheetName -> name of the worksheet where data will be placed (will be created if it does not exist)
        //   row       -> zero‑based start row (0 = first row)
        //   col       -> zero‑based start column (0 = first column)
        try
        {
            workbook.ImportXml(xmlFilePath, "Sheet1", 0, 0);
            Console.WriteLine("XML data imported successfully into the workbook.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during ImportXml: {ex.Message}");
            return;
        }

        // 4. Save the workbook to verify the import.
        try
        {
            workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved at: {outputWorkbookPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }

        // 5. Optional: List the names of XML maps now present in the workbook.
        try
        {
            if (workbook.Worksheets.XmlMaps.Count > 0)
            {
                Console.WriteLine("XML Maps present in the workbook:");
                foreach (XmlMap map in workbook.Worksheets.XmlMaps)
                {
                    Console.WriteLine($"- Map Name: {map.Name}, Root Element: {map.RootElementName}");
                }
            }
            else
            {
                Console.WriteLine("No XML maps were created.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error accessing XmlMaps: {ex.Message}");
        }
    }
}