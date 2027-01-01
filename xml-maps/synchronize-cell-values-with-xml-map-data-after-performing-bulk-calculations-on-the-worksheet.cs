using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace SyncXmlMapDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the XML data file (replace with your actual file if needed)
                string xmlDataPath = "SampleData.xml";

                // Ensure the XML file exists; if not, create a simple sample XML
                if (!File.Exists(xmlDataPath))
                {
                    string sampleXml = @"<?xml version='1.0' encoding='UTF-8'?>
<Root>
    <Item>
        <Name>Apple</Name>
        <Quantity>10</Quantity>
        <Price>1.5</Price>
    </Item>
    <Item>
        <Name>Banana</Name>
        <Quantity>20</Quantity>
        <Price>0.8</Price>
    </Item>
</Root>";
                    File.WriteAllText(xmlDataPath, sampleXml);
                }

                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet and give it a friendly name
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // Add an XmlMap based on the XML file
                int xmlMapIndex = workbook.Worksheets.XmlMaps.Add(xmlDataPath);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[xmlMapIndex];

                // Import the XML data into the worksheet starting at cell A1
                workbook.ImportXml(xmlDataPath, worksheet.Name, 0, 0);

                // Determine the used range of the worksheet after import
                int firstRow = worksheet.Cells.MinRow;
                int firstCol = worksheet.Cells.MinColumn;
                int lastRow = worksheet.Cells.MaxRow;
                int lastCol = worksheet.Cells.MaxColumn;

                // Guard against empty import (Aspose may return -1 for MaxRow/MaxColumn)
                if (firstRow < 0) firstRow = 0;
                if (firstCol < 0) firstCol = 0;
                if (lastRow < firstRow) lastRow = firstRow;
                if (lastCol < firstCol) lastCol = firstCol;

                // Add a ListObject (table) covering the imported data range.
                ListObjectCollection tables = worksheet.ListObjects;
                int tableIndex = tables.Add(firstRow, firstCol, lastRow, lastCol, true);
                ListObject table = tables[tableIndex];
                table.DisplayName = "ItemsTable";

                // Verify that the table is linked to the XmlMap
                if (table.XmlMap != null)
                {
                    Console.WriteLine($"Table '{table.DisplayName}' is linked to XmlMap '{table.XmlMap.Name}'.");
                }
                else
                {
                    Console.WriteLine("Warning: Table is not linked to any XmlMap.");
                }

                // -----------------------------------------------------------------
                // Perform bulk calculations on the worksheet.
                // Example: Add a new column "Total" = Quantity * Price
                // -----------------------------------------------------------------
                int totalColumnIndex = lastCol + 1;
                worksheet.Cells[0, totalColumnIndex].PutValue("Total");

                // Apply formula to each data row (excluding header)
                for (int row = firstRow + 1; row <= lastRow; row++)
                {
                    // Quantity column is assumed to be column 1 (B) and Price column column 2 (C)
                    string quantityCell = CellsHelper.CellIndexToName(row, 1);
                    string priceCell = CellsHelper.CellIndexToName(row, 2);
                    string formula = $"={quantityCell}*{priceCell}";
                    worksheet.Cells[row, totalColumnIndex].Formula = formula;
                }

                // Recalculate all formulas in the workbook
                workbook.CalculateFormula();

                // Expand the ListObject to include the new "Total" column
                table.Resize(table.StartRow, table.StartColumn, table.EndRow, totalColumnIndex, true);

                // -----------------------------------------------------------------
                // Synchronize the updated cell values back to the XML map.
                // -----------------------------------------------------------------
                string outputXmlPath = "UpdatedData.xml";
                try
                {
                    // Export the current worksheet data to XML using the map name.
                    workbook.ExportXml(xmlMap.Name, outputXmlPath);
                    Console.WriteLine($"XML map synchronized successfully. Output written to '{outputXmlPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during XML export: {ex.Message}");
                }

                // Optionally, save the workbook for inspection
                string workbookPath = "SyncXmlMapDemo.xlsx";
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{workbookPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}