// Title: C# example: add an internal worksheet hyperlink from Sheet1!A1 to Sheet2!B2 with Aspose.Cells
// Common Searches: how to create an internal hyperlink to a cell on another worksheet using Aspose.Cells in C# | Aspose.Cells C# add hyperlink that points to Sheet2 B2 | C# code sample for linking Sheet1 A1 to Sheet2 B2 with internal Excel address format | using Hyperlinks.Add to reference a cell in a different sheet with Aspose.Cells | Aspose.Cells internal address format hyperlink example for Xlsx files
// Tags: add internal worksheet hyperlink Aspose.Cells C# | hyperlink between worksheets Aspose.Cells Xlsx | Hyperlinks.Add method internal address Aspose.Cells | reference another sheet cell Aspose.Cells C# | internal Excel address format Aspose.Cells | create hyperlink with screen tip Aspose.Cells

using System;
using Aspose.Cells;

namespace HyperlinkInternalReferenceDemo
{
    // The C# program creates a workbook with two sheets, writes sample data, and uses Aspose.Cells' Hyperlinks.Add method to place an internal hyperlink in Sheet1!A1 that points to Sheet2!B2 using the Excel address format, sets a screen tip, and saves the file as an Xlsx workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the default first worksheet (Sheet1)
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Sheet1";

                // Add a second worksheet
                int sheet2Index = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[sheet2Index];
                sheet2.Name = "Sheet2";

                // Put some sample data in both sheets
                sheet1.Cells["A1"].PutValue("Go to Sheet2!B2");
                sheet2.Cells["B2"].PutValue("Target Cell");

                // Create a hyperlink in Sheet1!A1 that points to Sheet2!B2
                // Internal Excel address format requires the sheet name in single quotes if it contains spaces,
                // otherwise the name alone is sufficient.
                // The address must start with an equal sign when using a formula-like reference.
                string internalAddress = "Sheet2!B2";

                // Add the hyperlink.
                // Overload: Add(string firstRow, int firstColumn, int totalRows, int totalColumns, string address)
                // Here we hyperlink a single cell (A1) so totalRows = 1, totalColumns = 1.
                sheet1.Hyperlinks.Add("A1", 1, 1, internalAddress);

                // Optional: set a screen tip for the hyperlink
                sheet1.Hyperlinks[0].ScreenTip = "Click to jump to Sheet2!B2";

                // Save the workbook
                string outputPath = "HyperlinkInternalReference.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Hyperlink created in Sheet1!A1 pointing to Sheet2!B2 using internal address format.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
