// Title: Import XML data into an Excel worksheet and generate a formatted ListObject table using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# import XML file into worksheet and create table | How to map XML elements to Excel table columns with Aspose.Cells | Create a ListObject from imported XML data with header detection in C# | Apply built‑in table style after importing XML into Excel using Aspose.Cells | Generate a sample XML file when missing and import it with Aspose.Cells
// Tags: ImportXml method Excel worksheet | Create ListObject from imported data | Automatic header detection ListObject | TableStyleMedium9 application | C# generate sample XML for import

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace XmlToTableImport
{
    // The example creates a new Workbook, imports XML data from a file into the first worksheet using the ImportXml method, determines the used range, adds a ListObject (Excel table) that treats the first row as headers, assigns a display name, applies the TableStyleMedium9 style, and saves the result as an XLSX file. If the XML source is absent, a simple sample XML file is generated automatically.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the XML file. You can pass a custom path as the first argument.
            string xmlFilePath = args.Length > 0 ? args[0] : "data.xml";

            // Ensure the XML file exists. If not, create a simple sample file.
            if (!File.Exists(xmlFilePath))
            {
                Console.WriteLine($"XML file \"{xmlFilePath}\" not found. Creating a sample XML file.");
                string sampleXml = @"<?xml version='1.0' encoding='UTF-8'?>
<Products>
    <Product>
        <Name>Apple</Name>
        <Price>1.20</Price>
        <Quantity>50</Quantity>
    </Product>
    <Product>
        <Name>Banana</Name>
        <Price>0.80</Price>
        <Quantity>80</Quantity>
    </Product>
    <Product>
        <Name>Orange</Name>
        <Price>1.00</Price>
        <Quantity>60</Quantity>
    </Product>
</Products>";
                File.WriteAllText(xmlFilePath, sampleXml);
                Console.WriteLine($"Sample XML file created at \"{Path.GetFullPath(xmlFilePath)}\".");
            }

            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Import the XML data into the first worksheet starting at cell A1 (row 0, column 0).
                workbook.ImportXml(xmlFilePath, "Sheet1", 0, 0);

                // Get reference to the worksheet where data was imported.
                Worksheet worksheet = workbook.Worksheets["Sheet1"];

                // Determine the used range after import.
                int maxRow = worksheet.Cells.MaxDataRow;
                int maxCol = worksheet.Cells.MaxDataColumn;

                // Create a table (ListObject) that covers the imported data.
                // The first parameter (true) indicates that the first row contains column headers.
                int tableIndex = worksheet.ListObjects.Add(0, 0, maxRow, maxCol, true);
                ListObject table = worksheet.ListObjects[tableIndex];

                // Give the table a meaningful display name (use DisplayName instead of Name for compatibility).
                table.DisplayName = "ProductsTable";

                // Apply a built‑in table style (optional).
                table.TableStyleType = TableStyleType.TableStyleMedium9;

                // Save the workbook.
                string outputPath = "XmlImportedTable.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"XML data successfully imported and mapped to table \"{table.DisplayName}\".");
                Console.WriteLine($"Workbook saved to \"{Path.GetFullPath(outputPath)}\".");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.WriteLine("An error occurred while importing XML to a table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
