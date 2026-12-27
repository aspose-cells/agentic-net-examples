using System;
using Aspose.Cells;

class ExportWorkbookToCustomXml
{
    static void Main()
    {
        try
        {
            // Create a new workbook and access the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some sample data
            sheet.Cells["A1"].PutValue("Name");
            sheet.Cells["B1"].PutValue("Score");
            sheet.Cells["A2"].PutValue("Alice");
            sheet.Cells["B2"].PutValue(85);
            sheet.Cells["A3"].PutValue("Bob");
            sheet.Cells["B3"].PutValue(92);

            // Configure XML save options (default constructor)
            XmlSaveOptions xmlOptions = new XmlSaveOptions();
            // Additional options can be set here, e.g., xmlOptions.ExportDataOnly = true;

            // Export the workbook to an XML file using the specified options
            string outputPath = "ExportedWorkbook.xml";
            workbook.Save(outputPath, xmlOptions);
            Console.WriteLine($"Workbook exported successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}