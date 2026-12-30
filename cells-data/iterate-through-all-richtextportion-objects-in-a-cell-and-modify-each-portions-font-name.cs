using System;
using System.IO;
using Aspose.Cells;

namespace RichTextPortionFontModifier
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "RichTextPortionFontModified.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Target cell that will contain rich text
                Cell targetCell = worksheet.Cells["A1"];

                // Initialize the cell with two portions of text
                string firstPortion = "First portion. ";
                string secondPortion = "Second portion.";
                targetCell.PutValue(firstPortion + secondPortion);

                // Retrieve character formatting for the whole cell
                // GetCharacters returns an array of FontSetting objects,
                // each representing formatting for a single character.
                FontSetting[] characters = targetCell.GetCharacters();

                // Modify the font name for each character (i.e., each portion)
                foreach (FontSetting charSetting in characters)
                {
                    if (charSetting?.Font != null)
                    {
                        charSetting.Font.Name = "Times New Roman";
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}