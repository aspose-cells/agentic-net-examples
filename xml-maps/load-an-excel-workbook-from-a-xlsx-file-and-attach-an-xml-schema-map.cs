using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables; // Required for ListObject

namespace AttachXmlSchemaMapDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: path to the existing .xlsx workbook and path to the XML schema (.xsd) file.
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: AttachXmlSchemaMapDemo <WorkbookPath.xlsx> <SchemaPath.xsd>");
                return;
            }

            string workbookPath = args[0];
            string schemaPath = args[1];

            // Validate input files
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            if (!File.Exists(schemaPath))
            {
                Console.WriteLine($"Error: XML schema file not found at '{schemaPath}'.");
                return;
            }

            try
            {
                // Load the existing workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook '{Path.GetFileName(workbookPath)}' loaded successfully.");

                // Add the XML schema map to the workbook's XmlMaps collection
                int mapIndex = workbook.Worksheets.XmlMaps.Add(schemaPath);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                // Display basic information about the added map
                Console.WriteLine("XML Schema Map added:");
                Console.WriteLine($"  Index      : {mapIndex}");
                Console.WriteLine($"  Name       : {xmlMap.Name}");
                Console.WriteLine($"  RootElement: {xmlMap.RootElementName}");

                // OPTIONAL: Demonstrate attaching the map to a ListObject (table) if desired.
                Worksheet sheet = workbook.Worksheets[0];

                // Ensure there is some data to form a table.
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alpha");
                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Beta");

                // Add a ListObject (table) covering the data range.
                int listObjectIndex = sheet.ListObjects.Add(0, 0, 2, 1, true);
                ListObject listObject = sheet.ListObjects[listObjectIndex];

                // Note: ListObject.Name property is not available in this version; we use the default name.
                Console.WriteLine($"ListObject created at range ({listObject.StartRow},{listObject.StartColumn}) to ({listObject.EndRow},{listObject.EndColumn}).");

                // Save the modified workbook to a new file.
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory,
                    Path.GetFileNameWithoutExtension(workbookPath) + "_WithXmlMap.xlsx");

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with attached XML schema map to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}