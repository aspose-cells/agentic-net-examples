// Title: Copy a worksheet from one Excel workbook to another while preserving cell styles using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy worksheet to another workbook keep formatting | How to duplicate an Excel sheet with styles using Aspose.Cells .NET | Preserve header cell style when copying worksheet between workbooks in C# | Worksheets.AddCopy example for copying worksheets with formatting in Aspose.Cells | Copy worksheet with styles from source.xlsx to destination.xlsx using Aspose.Cells
// Tags: Worksheets.AddCopy method preserving cell formatting | transfer worksheet styles between Excel workbooks C# | retain header formatting during worksheet copy Aspose.Cells | Excel sheet duplication with style retention using Aspose.Cells | C# copy worksheet preserving background color Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

// The example loads or creates a source workbook, applies a bold white‑on‑dark‑blue style to the header row, creates an empty destination workbook, removes its default sheet, and then uses Worksheets.AddCopy to copy the source worksheet while retaining all cell styles. It verifies the header style and saves both workbooks as XLSX files.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create (or load) the source workbook and populate it with data
            // -----------------------------------------------------------------
            string sourcePath = "Source.xlsx";

            // Load existing workbook or create a new one
            Workbook sourceWb;
            if (File.Exists(sourcePath))
            {
                sourceWb = new Workbook(sourcePath);
            }
            else
            {
                sourceWb = new Workbook();
                Worksheet srcSheet = sourceWb.Worksheets[0];
                srcSheet.Name = "DataSheet";

                // Fill some cells
                srcSheet.Cells["A1"].PutValue("Product");
                srcSheet.Cells["B1"].PutValue("Price");
                srcSheet.Cells["A2"].PutValue("Apple");
                srcSheet.Cells["B2"].PutValue(1.25);
                srcSheet.Cells["A3"].PutValue("Banana");
                srcSheet.Cells["B3"].PutValue(0.80);

                // Apply a style to the header row (A1:B1)
                Style headerStyle = sourceWb.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.Font.Color = Color.White;
                headerStyle.ForegroundColor = Color.DarkBlue;
                headerStyle.Pattern = BackgroundType.Solid;

                StyleFlag flag = new StyleFlag { All = true };
                srcSheet.Cells.CreateRange("A1:B1").ApplyStyle(headerStyle, flag);

                // Save the source workbook (optional, just for inspection)
                sourceWb.Save(sourcePath, SaveFormat.Xlsx);
                Console.WriteLine($"Source workbook saved to '{sourcePath}'.");
            }

            // Reference to the source worksheet (assumes the first sheet)
            Worksheet srcWorksheet = sourceWb.Worksheets[0];

            // -----------------------------------------------------------------
            // 2. Create the destination workbook
            // -----------------------------------------------------------------
            string destPath = "Destination.xlsx";
            Workbook destWb = new Workbook(); // starts with a default empty sheet

            // Remove the default sheet for a clean workbook
            if (destWb.Worksheets.Count > 0)
                destWb.Worksheets.RemoveAt(0);

            // -----------------------------------------------------------------
            // 3. Copy the worksheet from source to destination preserving styles
            // -----------------------------------------------------------------
            // AddCopy expects the worksheet name, not the Worksheet object
            int newIndex = destWb.Worksheets.AddCopy(srcWorksheet.Name);
            Worksheet copiedSheet = destWb.Worksheets[newIndex];
            Console.WriteLine($"Worksheet '{srcWorksheet.Name}' copied to destination workbook as '{copiedSheet.Name}'.");

            // -----------------------------------------------------------------
            // 4. Verify that a style was preserved (optional)
            // -----------------------------------------------------------------
            Style copiedHeaderStyle = copiedSheet.Cells["A1"].GetStyle();
            Console.WriteLine("Copied header style:");
            Console.WriteLine($"  Font Bold: {copiedHeaderStyle.Font.IsBold}");
            Console.WriteLine($"  Font Color: {copiedHeaderStyle.Font.Color}");
            Console.WriteLine($"  Background Color: {copiedHeaderStyle.ForegroundColor}");
            Console.WriteLine($"  Pattern: {copiedHeaderStyle.Pattern}");

            // -----------------------------------------------------------------
            // 5. Save the destination workbook
            // -----------------------------------------------------------------
            destWb.Save(destPath, SaveFormat.Xlsx);
            Console.WriteLine($"Destination workbook saved to '{destPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
