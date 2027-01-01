using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportActiveSheetToXml
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add some sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // First (default) worksheet
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "FirstSheet";
                sheet1.Cells["A1"].PutValue("Data from the first sheet");
                sheet1.Cells["A2"].PutValue(123);

                // Add a second worksheet
                Worksheet sheet2 = workbook.Worksheets.Add("SecondSheet");
                sheet2.Cells["A1"].PutValue("Data from the second (active) sheet");
                sheet2.Cells["A2"].PutValue(456);

                // -----------------------------------------------------------------
                // 2. Set the second worksheet as the active sheet.
                // -----------------------------------------------------------------
                workbook.Worksheets.ActiveSheetIndex = 1; // zero‑based index

                // -----------------------------------------------------------------
                // 3. Prepare save options.
                //    TxtSaveOptions is used for text based formats (CSV, TSV, XML, …).
                //    Setting ExportAllSheets = false ensures only the active sheet
                //    is written to the output file.
                // -----------------------------------------------------------------
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Xml);
                saveOptions.ExportAllSheets = false; // export only the active sheet

                // -----------------------------------------------------------------
                // 4. Export the active sheet to an XML file.
                // -----------------------------------------------------------------
                string outputFile = "ActiveSheetExport.xml";
                workbook.Save(outputFile, saveOptions);

                Console.WriteLine($"Successfully exported the active sheet to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}