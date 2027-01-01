using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables; // Required for ListObject and TableStyleType

namespace XmlToTableImport
{
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // Configuration
            // ------------------------------------------------------------
            // Path to the source XML file. Change this to point to your XML.
            const string xmlFilePath = "data.xml";

            // Name of the worksheet where the data will be imported.
            const string sheetName = "ImportedData";

            // Output Excel file.
            const string outputFile = "ImportedTable.xlsx";

            // ------------------------------------------------------------
            // Validate input XML file
            // ------------------------------------------------------------
            if (!File.Exists(xmlFilePath))
            {
                Console.WriteLine($"Error: XML file not found at '{Path.GetFullPath(xmlFilePath)}'.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add a worksheet.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = sheetName;

                // ------------------------------------------------------------
                // 2. Add an XML map to the workbook.
                // ------------------------------------------------------------
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlFilePath);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
                Console.WriteLine($"XML Map added. Name: {xmlMap.Name}, Root Element: {xmlMap.RootElementName}");

                // ------------------------------------------------------------
                // 3. Import the XML data into the worksheet.
                // ------------------------------------------------------------
                workbook.ImportXml(xmlFilePath, sheetName, 0, 0);
                Console.WriteLine("XML data imported into worksheet.");

                // ------------------------------------------------------------
                // 4. Determine the used range (rows & columns) after import.
                // ------------------------------------------------------------
                int maxRow = worksheet.Cells.MaxDataRow;      // zero‑based index of last row with data
                int maxCol = worksheet.Cells.MaxDataColumn;   // zero‑based index of last column with data

                // ------------------------------------------------------------
                // 5. Create a ListObject (Excel Table) that covers the imported data.
                // ------------------------------------------------------------
                int totalRows = maxRow + 1; // convert to count
                int totalCols = maxCol + 1;

                // Add returns the index of the created table; retrieve the ListObject via the collection.
                int tableIndex = worksheet.ListObjects.Add(0, 0, totalRows, totalCols, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                table.DisplayName = "ImportedXmlTable";
                table.ShowTableStyleFirstColumn = true;
                table.ShowTableStyleLastColumn = true;
                table.TableStyleType = TableStyleType.TableStyleMedium9;

                // Verify the association with the XML map.
                if (table.XmlMap != null)
                {
                    Console.WriteLine($"Table is linked to XML Map: {table.XmlMap.Name}");
                }
                else
                {
                    Console.WriteLine("Warning: Table is not linked to an XML Map.");
                }

                // ------------------------------------------------------------
                // 6. Save the workbook.
                // ------------------------------------------------------------
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputFile)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}