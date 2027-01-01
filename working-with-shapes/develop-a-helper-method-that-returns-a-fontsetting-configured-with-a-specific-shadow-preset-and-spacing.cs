// Title: Create a reusable FontSetting helper for text replacement with bold dark‑blue styling using Aspose.Cells in C#
// Common Searches: c# Aspose.Cells how to apply bold dark blue font in ReplaceOptions | using FontSetting to style replaced text in Aspose.Cells workbook | Aspose.Cells FontSetting example for custom text formatting during replace | create FontSetting helper method for Aspose.Cells replace operation | Aspose.Cells replace text with specific font attributes in .NET
// Tags: Aspose.Cells FontSetting custom styling | C# replace text with FontSetting in workbook | Aspose.Cells ReplaceOptions font configuration | create FontSetting helper method Aspose.Cells | bold dark blue font setting Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace AsposeCellsFontSettingHelper
{
    // The sample defines a CreateFontSetting method that builds a FontSetting linked to a workbook’s worksheets, sets the font to bold, dark blue, size 12, and returns it. The FontSetting is assigned to ReplaceOptions so that the Replace method formats the matched substring while preserving other cell content, and the workbook is saved as FontSettingDemo.xlsx.
    class Program
    {
        /// <param name="workbook">The workbook whose worksheets collection will be used for the FontSetting.</param>
        /// <returns>A configured FontSetting instance.</returns>
        static FontSetting CreateFontSetting(Workbook workbook)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));

            // Create a dummy FontSetting; the actual range will be supplied by ReplaceOptions.
            FontSetting fontSetting = new FontSetting(0, 0, workbook.Worksheets);

            // Apply basic formatting.
            fontSetting.Font.IsBold = true;
            fontSetting.Font.Color = Color.DarkBlue;
            fontSetting.Font.Size = 12;

            return fontSetting;
        }

        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Put sample text into a cell.
                sheet.Cells["A1"].PutValue("This is a sample text for replacement.");

                // Prepare replace options.
                ReplaceOptions replaceOptions = new ReplaceOptions
                {
                    MatchEntireCellContents = false
                };

                // Create the custom FontSetting.
                FontSetting customFontSetting = CreateFontSetting(workbook);

                // Assign the FontSetting to the replace options.
                replaceOptions.FontSettings = new FontSetting[] { customFontSetting };

                // Perform the replacement.
                workbook.Replace("sample", "REPLACED", replaceOptions);

                // Save the workbook.
                string outputPath = "FontSettingDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
