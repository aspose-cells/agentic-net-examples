using System;
using System.IO;
using Aspose.Cells;

namespace XmlMapEnumeratorDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine workbook path (first argument or default)
            string workbookPath = args.Length > 0 ? args[0] : "SampleWorkbook.xlsx";

            // Ensure Aspose.Cells can locate the license if you have one (optional)
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            try
            {
                Workbook workbook;

                if (File.Exists(workbookPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                else
                {
                    // Create a new workbook if the file does not exist
                    workbook = new Workbook();
                    Console.WriteLine($"Workbook \"{workbookPath}\" not found. Created a new workbook.");
                }

                // Access the XmlMapCollection
                XmlMapCollection xmlMaps = workbook.Worksheets.XmlMaps;

                // If there are no XmlMaps, create a temporary one for demonstration
                if (xmlMaps.Count == 0)
                {
                    Console.WriteLine("No XmlMaps found. Adding a temporary XmlMap for demonstration.");

                    // Create a simple XML file on disk
                    string tempXmlPath = Path.Combine(Path.GetTempPath(), "TempDemoMap.xml");
                    string xmlContent = @"<?xml version=""1.0"" encoding=""utf-8""?>
<Root>
    <Item>
        <Name>DemoItem</Name>
        <Value>123</Value>
    </Item>
</Root>";

                    File.WriteAllText(tempXmlPath, xmlContent);

                    // Add the XML map (Add expects a file path)
                    int mapIndex = xmlMaps.Add(tempXmlPath);
                    XmlMap addedMap = xmlMaps[mapIndex];
                    addedMap.Name = "DemoMap";

                    Console.WriteLine($"Added temporary XmlMap \"{addedMap.Name}\" with root element \"{addedMap.RootElementName}\".");

                    // Clean up the temporary file after adding (Aspose loads the file content immediately)
                    try { File.Delete(tempXmlPath); } catch { /* ignore cleanup errors */ }
                }

                // Enumerate and log each XmlMap's Name and RootElementName
                Console.WriteLine("\n--- XmlMap Collection Details ---");
                for (int i = 0; i < xmlMaps.Count; i++)
                {
                    XmlMap map = xmlMaps[i];
                    string mapName = string.IsNullOrEmpty(map.Name) ? "(no name)" : map.Name;
                    string rootName = string.IsNullOrEmpty(map.RootElementName) ? "(no root element)" : map.RootElementName;

                    Console.WriteLine($"Map #{i + 1}");
                    Console.WriteLine($"  Name           : {mapName}");
                    Console.WriteLine($"  RootElementName: {rootName}");
                }
                Console.WriteLine("--- End of XmlMap Collection ---\n");

                // Optionally save the workbook (preserves any added maps)
                workbook.Save(workbookPath);
                Console.WriteLine($"Workbook saved to \"{workbookPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing XmlMaps:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}