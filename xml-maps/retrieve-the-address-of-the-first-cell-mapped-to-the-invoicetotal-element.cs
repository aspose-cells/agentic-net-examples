using System;
using Aspose.Cells;

namespace XmlMapQueryDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Sample XML containing an Invoice with a Total element
            string xmlData = @"<?xml version='1.0' encoding='UTF-8'?>
                <Invoice>
                    <Header>
                        <Date>2023-10-01</Date>
                        <Number>INV-1001</Number>
                    </Header>
                    <Items>
                        <Item>
                            <Description>Widget A</Description>
                            <Quantity>2</Quantity>
                            <Price>15.00</Price>
                        </Item>
                        <Item>
                            <Description>Widget B</Description>
                            <Quantity>1</Quantity>
                            <Price>25.00</Price>
                        </Item>
                    </Items>
                    <Total>55.00</Total>
                </Invoice>";

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Import the XML data into the first worksheet.
            // This automatically creates an XML map and maps the XML elements to cells.
            workbook.ImportXml(xmlData, "Sheet1", 0, 0);

            // Retrieve the first worksheet (where the XML was imported)
            Worksheet worksheet = workbook.Worksheets[0];

            // Get the XML map that was created during ImportXml
            if (workbook.Worksheets.XmlMaps.Count == 0)
            {
                Console.WriteLine("No XML map was created. Exiting.");
                return;
            }

            XmlMap xmlMap = workbook.Worksheets.XmlMaps[0];

            // Query the worksheet for cell areas mapped to the /Invoice/Total element
            // Use the modern GetAreasOfXmlMapQuery method (preferred over the obsolete XmlMapQuery)
            CellArea[] mappedAreas = worksheet.GetAreasOfXmlMapQuery("/Invoice/Total", xmlMap);

            if (mappedAreas == null || mappedAreas.Length == 0)
            {
                Console.WriteLine("No cells are mapped to the path '/Invoice/Total'.");
                return;
            }

            // Take the first mapped area (usually a single cell)
            CellArea firstArea = mappedAreas[0];

            // Convert the start row/column of the area to an A1 style address
            string cellAddress = CellsHelper.CellIndexToName(firstArea.StartRow, firstArea.StartColumn);

            // Output the result
            Console.WriteLine($"The first cell mapped to '/Invoice/Total' is: {cellAddress}");

            // Optional: display the value stored in that cell
            Cell mappedCell = worksheet.Cells[firstArea.StartRow, firstArea.StartColumn];
            Console.WriteLine($"Cell value: {mappedCell.StringValue}");

            // Save the workbook for inspection (optional)
            string outputPath = "InvoiceMapped.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}