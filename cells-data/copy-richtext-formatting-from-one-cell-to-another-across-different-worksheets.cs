// Title: Copy rich‑text formatting from one cell to another across worksheets with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy cell rich text to another worksheet | preserve character formatting when moving cells between sheets using Aspose.Cells | how to duplicate rich‑text fragments from source cell to destination cell in .NET | copy cell with multiple font styles across worksheets Aspose.Cells | transfer rich text cell content between worksheets in C#
// Tags: cell copy rich text Aspose.Cells | preserve character formatting Aspose.Cells | copy cell between worksheets .NET | rich text fragments copy Excel | Aspose.Cells copy cell style value

using System;
using System.Drawing;
using Aspose.Cells;

namespace RichTextCopyDemo
{
    // The example creates a workbook with a source worksheet containing cell A1 that holds rich‑text formatted in two fragments ("Hello " in red, size 12 and "World" in blue, bold, italic, size 14). Using the Cell.Copy method, it copies the entire cell—including value, formula, style, and rich‑text fragments—to cell B2 on a different worksheet, then saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet and rename it to "SourceSheet"
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "SourceSheet";

                // Add a second worksheet and rename it to "DestinationSheet"
                int destSheetIndex = workbook.Worksheets.Add();
                Worksheet destSheet = workbook.Worksheets[destSheetIndex];
                destSheet.Name = "DestinationSheet";

                // ------------------------------------------------------------
                // 1. Create rich‑text content in the source cell (A1)
                // ------------------------------------------------------------
                Cell sourceCell = sourceSheet.Cells["A1"];
                sourceCell.PutValue("Hello World");

                // First fragment: "Hello " in red color, size 12
                sourceCell.Characters(0, 6).Font.Color = Color.Red;
                sourceCell.Characters(0, 6).Font.Size = 12;

                // Second fragment: "World" in blue color, bold, italic, size 14
                sourceCell.Characters(6, 5).Font.Color = Color.Blue;
                sourceCell.Characters(6, 5).Font.IsBold = true;
                sourceCell.Characters(6, 5).Font.IsItalic = true;
                sourceCell.Characters(6, 5).Font.Size = 14;

                // ------------------------------------------------------------
                // 2. Copy the rich‑text formatting (and value) to another cell
                //    on a different worksheet (B2)
                // ------------------------------------------------------------
                Cell destCell = destSheet.Cells["B2"];
                destCell.Copy(sourceCell); // copies value, formula, style, and rich‑text fragments

                // ------------------------------------------------------------
                // 3. Save the workbook to verify the result
                // ------------------------------------------------------------
                string outputPath = "RichTextCopyResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file to see the rich‑text copied from SourceSheet!A1 to DestinationSheet!B2.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
