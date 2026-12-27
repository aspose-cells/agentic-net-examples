using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// Alias to avoid conflict with System.Range introduced in C# 8.0
using AsposeRange = Aspose.Cells.Range;

class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new macro‑free workbook.
            Workbook workbook = new Workbook();

            // 2. Populate the first worksheet with sample data.
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleData";

            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Price");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(1.99);
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(0.99);
            sheet.Cells["A4"].PutValue("Cherry");
            sheet.Cells["B4"].PutValue(2.49);

            // Apply a simple style to the header row.
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;

            StyleFlag headerFlag = new StyleFlag
            {
                FontBold = true,
                CellShading = true
            };

            AsposeRange headerRange = sheet.Cells.CreateRange("A1:B1");
            headerRange.ApplyStyle(headerStyle, headerFlag);

            // 3. Set the worksheet zoom level to 90 percent.
            sheet.Zoom = 90;

            // 4. Configure HTML save options to preserve formatting.
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportGridLines = true,               // keep grid lines visible
                ExportImagesAsBase64 = true,          // embed images directly
                ExportActiveWorksheetOnly = false,    // export all worksheets
                ExportWorksheetCSSSeparately = false  // embed CSS in the same file
                // ExportColumnHeaders and ExportRowHeaders are not supported in this version
            };

            // 5. Save the workbook as HTML.
            string outputFile = "Workbook90Zoom.html";
            workbook.Save(outputFile, htmlOptions);

            Console.WriteLine($"Workbook successfully saved as HTML to '{outputFile}' with 90% zoom.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Error: " + ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}