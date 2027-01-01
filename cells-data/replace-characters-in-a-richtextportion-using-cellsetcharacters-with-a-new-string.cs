// Title: Replace a substring in a cell’s rich‑text portion using Aspose.Cells Cell.Characters in C#
// Common Searches: C# Aspose.Cells replace part of a cell's rich text while preserving formatting | using Cell.Characters to modify specific characters in an Excel worksheet with Aspose.Cells .NET | replace "World" with "Aspose" in a rich‑text cell programmatically in C# | apply different font styles to newly inserted text in an Aspose.Cells workbook | update cell A1 text and format the new substring using Aspose.Cells API
// Tags: replace substring cell characters Aspose.Cells C# | format rich‑text portion Cell.Characters Aspose.Cells | update cell value with new text Aspose.Cells .NET | apply font styling to specific characters Aspose.Cells | save workbook as XLSX Aspose.Cells example

using System;
using System.Drawing;
using Aspose.Cells;

namespace ReplaceRichTextPortionDemo
{
    // The example creates a workbook, writes "Hello World!" to cell A1, formats the "Hello" portion, replaces the "World" substring with "Aspose" using string manipulation and Cell.PutValue, then applies green italic formatting to the newly inserted text via Cell.Characters, outputs the final text, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Target cell
                Cell cell = sheet.Cells["A1"];

                // Set initial rich text value
                cell.PutValue("Hello World!");

                // ------------------------------------------------------------
                // 1. Format a portion of the text (e.g., "Hello")
                // ------------------------------------------------------------
                // Get the FontSetting for characters 0-4 ("Hello")
                FontSetting helloSetting = cell.Characters(0, 5);
                helloSetting.Font.Color = Color.Blue;
                helloSetting.Font.IsBold = true;
                helloSetting.Font.Size = 14;

                // ------------------------------------------------------------
                // 2. Replace a portion of the text ("World") with "Aspose"
                // ------------------------------------------------------------
                // Retrieve current text, replace the required substring, and set the new value
                string currentText = cell.StringValue;               // "Hello World!"
                string replacedText = currentText.Remove(6, 5)       // remove "World"
                                                    .Insert(6, "Aspose"); // insert "Aspose"
                cell.PutValue(replacedText);                         // "Hello Aspose!"

                // Apply formatting to the newly inserted text ("Aspose")
                FontSetting replaceSetting = cell.Characters(6, 6);
                replaceSetting.Font.Color = Color.Green;
                replaceSetting.Font.IsItalic = true;
                replaceSetting.Font.Size = 12;

                // ------------------------------------------------------------
                // 3. Verify the final cell text
                // ------------------------------------------------------------
                Console.WriteLine("Final cell text: " + cell.StringValue);
                // Expected output: "Hello Aspose!"

                // Save the workbook to verify the result in Excel
                string outputPath = "ReplaceRichTextPortionDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
