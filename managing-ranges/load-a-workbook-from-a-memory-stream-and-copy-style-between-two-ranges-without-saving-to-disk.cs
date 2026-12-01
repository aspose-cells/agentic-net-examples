// Title: Copy formatting from one range to another after loading an Excel workbook from a MemoryStream using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy formatting from source range to target range after loading workbook from MemoryStream | How to load an Excel file into a MemoryStream and transfer cell style between ranges in .NET | Copy style between ranges without saving the workbook to disk using Aspose.Cells | In‑memory Excel workbook style copy example C# Aspose.Cells | Load workbook from stream and duplicate range formatting Aspose.Cells .NET
// Tags: copy range style Aspose.Cells | load workbook from memory stream .NET | apply style flag all Aspose.Cells | in‑memory Excel formatting Aspose.Cells | range style transfer Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

// The example creates an Excel workbook entirely in memory, applies a bold white font on a dark blue background to range A1:B2, saves the workbook to a MemoryStream, reloads it from the stream, recreates the same source and target ranges, copies the style from the source range to the target range C1:D2 using CopyStyle, and prints the transferred style attributes to verify the operation.
class Program
{
    static void Main()
    {
        try
        {
            // Step 1: Create a workbook in memory and populate some data
            using (Workbook originalWorkbook = new Workbook())
            {
                Worksheet sheet = originalWorkbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Fill source cells with sample values
                cells["A1"].PutValue("Header");
                cells["A2"].PutValue(123);
                cells["B1"].PutValue("Data");
                cells["B2"].PutValue(456);

                // Define source and target ranges
                Aspose.Cells.Range sourceRange = cells.CreateRange("A1:B2");
                Aspose.Cells.Range targetRange = cells.CreateRange("C1:D2");

                // Step 2: Create a style and apply it to the source range
                Style style = originalWorkbook.CreateStyle();
                style.Font.IsBold = true;
                style.Font.Color = Color.White;
                style.ForegroundColor = Color.DarkBlue;
                style.Pattern = BackgroundType.Solid;

                // Apply the style to the source range (apply all style attributes)
                StyleFlag flag = new StyleFlag { All = true };
                sourceRange.ApplyStyle(style, flag);

                // Step 3: Save the workbook to a MemoryStream
                using (MemoryStream ms = new MemoryStream())
                {
                    originalWorkbook.Save(ms, SaveFormat.Xlsx);
                    ms.Position = 0; // Reset stream position for reading

                    // Step 4: Load a new workbook from the MemoryStream
                    Workbook loadedWorkbook = new Workbook(ms);
                    Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
                    Cells loadedCells = loadedSheet.Cells;

                    // Recreate the same ranges in the loaded workbook
                    Aspose.Cells.Range loadedSource = loadedCells.CreateRange("A1:B2");
                    Aspose.Cells.Range loadedTarget = loadedCells.CreateRange("C1:D2");

                    // Step 5: Copy style from source range to target range
                    loadedSource.CopyStyle(loadedTarget);

                    // Step 6: Verify that the style was copied by inspecting a cell in the target range
                    Cell targetCell = loadedTarget[0, 0]; // Cell C1
                    Style targetStyle = targetCell.GetStyle();

                    Console.WriteLine("Style copied to target range:");
                    Console.WriteLine($" - Font Bold: {targetStyle.Font.IsBold}");
                    Console.WriteLine($" - Font Color: {targetStyle.Font.Color}");
                    Console.WriteLine($" - Background Color: {targetStyle.ForegroundColor}");
                    Console.WriteLine($" - Pattern: {targetStyle.Pattern}");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
