using System;
using System.Collections.Generic;
using System.IO;
using System.Xml;
using Aspose.Cells;

namespace XmlMapValidationDemo
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// Usage:
        ///   XmlMapValidationDemo.exe <XmlFilePath> [XPathQuery]
        /// Example:
        ///   XmlMapValidationDemo.exe data.xml "/Root/Item"
        /// </summary>
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Parse command‑line arguments
            // ------------------------------------------------------------
            if (args.Length == 0)
            {
                Console.WriteLine("Error: XML file path is required.");
                Console.WriteLine("Usage: XmlMapValidationDemo.exe <XmlFilePath> [XPathQuery]");
                return;
            }

            string xmlFilePath = args[0];
            string xPathQuery = args.Length > 1 ? args[1] : "/Root/Item";

            if (!File.Exists(xmlFilePath))
            {
                Console.WriteLine($"Error: XML file not found at '{xmlFilePath}'.");
                return;
            }

            // ------------------------------------------------------------
            // 2. Load XML content
            // ------------------------------------------------------------
            string xmlContent;
            try
            {
                xmlContent = File.ReadAllText(xmlFilePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading XML file: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 3. Create a workbook and import the XML data
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            try
            {
                // ImportXml(string xml, string sheetName, int firstRow, int firstColumn)
                workbook.ImportXml(xmlContent, "Sheet1", 0, 0);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error importing XML into workbook: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 4. Retrieve the XmlMap that was created during import
            // ------------------------------------------------------------
            if (workbook.Worksheets.XmlMaps.Count == 0)
            {
                Console.WriteLine("No XmlMap was created during import. Validation cannot continue.");
                return;
            }

            XmlMap xmlMap = workbook.Worksheets.XmlMaps[0];
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 5. Query the worksheet for cell areas linked to the XPath
            // ------------------------------------------------------------
            CellArea[] linkedAreas;
            try
            {
                // Preferred modern API (non‑obsolete)
                linkedAreas = worksheet.GetAreasOfXmlMapQuery(xPathQuery, xmlMap);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error executing GetAreasOfXmlMapQuery: {ex.Message}");
                return;
            }

            if (linkedAreas == null || linkedAreas.Length == 0)
            {
                Console.WriteLine($"No cells are linked to the XPath '{xPathQuery}'.");
                return;
            }

            // ------------------------------------------------------------
            // 6. Parse the original XML to obtain expected values for the XPath
            // ------------------------------------------------------------
            XmlDocument doc = new XmlDocument();
            try
            {
                doc.LoadXml(xmlContent);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error parsing XML content: {ex.Message}");
                return;
            }

            XmlNodeList expectedNodes = doc.SelectNodes(xPathQuery);
            if (expectedNodes == null)
            {
                Console.WriteLine($"XPath '{xPathQuery}' did not return any nodes.");
                return;
            }

            // ------------------------------------------------------------
            // 7. Validate each linked cell against the corresponding XML node
            // ------------------------------------------------------------
            Console.WriteLine($"Validating linked cells for XPath '{xPathQuery}':");
            Console.WriteLine($"  Expected node count : {expectedNodes.Count}");
            Console.WriteLine($"  Linked cell count   : {linkedAreas.Length}");

            int minCount = Math.Min(expectedNodes.Count, linkedAreas.Length);
            bool allMatch = true;

            for (int i = 0; i < minCount; i++)
            {
                CellArea area = linkedAreas[i];
                // For most mappings the area is a single cell; we use the start cell.
                Cell cell = worksheet.Cells[area.StartRow, area.StartColumn];
                string cellAddress = CellsHelper.CellIndexToName(area.StartRow, area.StartColumn);
                string cellValue = cell.StringValue;
                string expectedValue = expectedNodes[i].InnerText;

                bool match = string.Equals(cellValue, expectedValue, StringComparison.Ordinal);
                allMatch &= match;

                Console.WriteLine($"  Cell {cellAddress}: Value = '{cellValue}' | Expected = '{expectedValue}' => {(match ? "OK" : "MISMATCH")}");
            }

            // If counts differ, report the discrepancy
            if (expectedNodes.Count != linkedAreas.Length)
            {
                Console.WriteLine("Warning: Number of linked cells does not match number of XML nodes.");
                allMatch = false;
            }

            // ------------------------------------------------------------
            // 8. Final result
            // ------------------------------------------------------------
            if (allMatch)
            {
                Console.WriteLine("Validation succeeded: All linked cells match the XML data.");
            }
            else
            {
                Console.WriteLine("Validation failed: One or more linked cells do not match the XML data.");
            }

            // ------------------------------------------------------------
            // 9. Save the workbook for visual inspection (optional)
            // ------------------------------------------------------------
            string outputPath = "ValidatedWorkbook.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}