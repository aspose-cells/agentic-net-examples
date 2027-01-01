// Title: CopyStyle to inherit text wrap style for long text cells in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy text wrap style from one range to another | how to enable automatic text wrapping for generated cells using CopyStyle | inherit text wrapping when populating cells with long strings in Aspose.Cells | auto fit rows after applying copied style in Aspose.Cells C# example | apply text wrap style to destination worksheet using Aspose.Cells API
// Tags: CopyStyle text wrap inheritance Aspose.Cells | apply text wrapping to range C# | auto-fit rows after style copy Aspose.Cells | populate cells with long text Aspose.Cells | smart markers style inheritance Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace TextWrapInheritanceDemo
{
    // The example creates a source worksheet with a style that has text wrapping enabled, copies that style to a matching range on a destination worksheet using CopyStyle, fills the destination cells with a long text string, auto‑fits rows and columns to display the wrapped content, and saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -----------------------------
                // 1. Prepare source worksheet with a style that has text wrapping enabled
                // -----------------------------
                Worksheet srcSheet = workbook.Worksheets[0];
                srcSheet.Name = "Source";

                // Define a source range (A1:D5)
                Aspose.Cells.Range srcRange = srcSheet.Cells.CreateRange("A1:D5");

                // Create a style and enable text wrapping
                Style wrapStyle = workbook.CreateStyle();
                wrapStyle.IsTextWrapped = true;
                wrapStyle.Font.Name = "Calibri";
                wrapStyle.Font.Size = 12;
                wrapStyle.ForegroundColor = Color.LightYellow;
                wrapStyle.Pattern = BackgroundType.Solid;

                // Apply the style to the source range
                srcRange.SetStyle(wrapStyle);

                // -----------------------------
                // 2. Create destination worksheet and copy the style from source range
                // -----------------------------
                int destIndex = workbook.Worksheets.Add();
                Worksheet destSheet = workbook.Worksheets[destIndex];
                destSheet.Name = "Destination";

                // Define a destination range (A1:D5) that will receive the copied style
                Aspose.Cells.Range destRange = destSheet.Cells.CreateRange("A1:D5");
                destRange.CopyStyle(srcRange); // Inherit the text wrap setting

                // -----------------------------
                // 3. Populate destination cells with long text to demonstrate wrapping
                // -----------------------------
                string longText = "This is a very long piece of text that should automatically wrap inside the cell because the style has text wrapping enabled. " +
                                  "It contains multiple sentences to ensure the wrapping behavior is clearly visible when the workbook is opened.";

                // Fill each cell in the destination range with the long text
                for (int row = 0; row < 5; row++)
                {
                    for (int col = 0; col < 4; col++)
                    {
                        Cell cell = destSheet.Cells[row, col];
                        cell.PutValue(longText);
                    }
                }

                // Auto‑fit rows to show wrapped text properly
                for (int row = 0; row < 5; row++)
                {
                    destSheet.AutoFitRow(row);
                }

                // Optionally auto‑fit columns as well (helps visual layout)
                destSheet.AutoFitColumns();

                // -----------------------------
                // 4. Save the workbook
                // -----------------------------
                string outputPath = "TextWrapInheritanceDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
