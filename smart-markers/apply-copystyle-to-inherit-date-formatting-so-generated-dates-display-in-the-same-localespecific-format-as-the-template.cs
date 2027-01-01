// Title: Copy locale‑specific date format from a template workbook to generated cells using Aspose.Cells CopyStyle in C#
// Common Searches: aspnet copy date style from template workbook using Aspose.Cells C# | how to apply template date formatting to new cells with Aspose.Cells Range.CopyStyle | inherit locale specific date format when writing dates with Aspose.Cells | copy cell style between workbooks Aspose.Cells C# example | populate date column with same format as template using Aspose.Cells
// Tags: CopyStyle date format Aspose.Cells | template-driven date styling C# | range style inheritance Aspose.Cells | locale-aware date formatting Aspose.Cells | generate dates with copied cell style C#

using System;
using System.IO;
using Aspose.Cells;

// The example loads a template workbook that contains a date‑formatted cell, copies its style to a destination range in a new workbook using Range.CopyStyle, writes consecutive dates into the styled cells, and saves the result, preserving the locale‑specific date format.
class Program
{
    static void Main()
    {
        try
        {
            // Path to the template workbook that contains the desired date style.
            string templatePath = "TemplateWithDateStyle.xlsx";

            // Verify that the template file exists to avoid FileNotFoundException.
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Template file not found: {Path.GetFullPath(templatePath)}");
                Console.WriteLine("Please place a workbook with a date‑formatted cell at the specified location and retry.");
                return;
            }

            // Load the template workbook.
            Workbook templateWb = new Workbook(templatePath);
            Worksheet templateWs = templateWb.Worksheets[0];

            // Define the source range that holds the date style (cell A1 in the template).
            Aspose.Cells.Range srcRange = templateWs.Cells.CreateRange("A1");

            // Create a new workbook where dates will be generated.
            Workbook outWb = new Workbook();
            Worksheet outWs = outWb.Worksheets[0];

            // Destination range where dates will be written (e.g., B2:B6).
            Aspose.Cells.Range destRange = outWs.Cells.CreateRange("B2:B6");

            // Copy the style (including locale‑specific date format) from the source range.
            destRange.CopyStyle(srcRange);

            // Populate the destination cells with consecutive dates.
            DateTime startDate = DateTime.Today;
            for (int i = 0; i < destRange.RowCount; i++)
            {
                int row = destRange.FirstRow + i;
                int col = destRange.FirstColumn;
                outWs.Cells[row, col].PutValue(startDate.AddDays(i));
                // The copied style is already applied; no further action needed.
            }

            // Save the resulting workbook.
            string outputPath = "OutputWithCopiedDateStyle.xlsx";
            outWb.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to: {Path.GetFullPath(outputPath)}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
