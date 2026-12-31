using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace TextBoxTagValidator
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects the source Excel file path as the first argument.
        /// </summary>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Configuration – adjust as needed
            // -----------------------------------------------------------------
            string sourcePath = args.Length > 0 ? args[0] : "Input.xlsx";
            string outputPath = Path.Combine(Path.GetDirectoryName(sourcePath) ?? "", "Output.xlsx");

            // Tags that must be present in every TextBox
            List<string> requiredTags = new List<string> { "{{TAG_1}}", "{{TAG_2}}" };

            // Replacement values for the tags (used after validation)
            Dictionary<string, string> tagReplacements = new Dictionary<string, string>
            {
                { "{{TAG_1}}", "ReplacementValue1" },
                { "{{TAG_2}}", "ReplacementValue2" }
            };

            // -----------------------------------------------------------------
            // Load workbook
            // -----------------------------------------------------------------
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file not found – {sourcePath}");
                return;
            }

            Workbook workbook;
            try
            {
                workbook = new Workbook(sourcePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // Process each worksheet
            // -----------------------------------------------------------------
            bool anyValidationError = false;

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Console.WriteLine($"Processing worksheet: {sheet.Name}");

                // Validate TextBoxes
                List<TextBox> validTextBoxes = ValidateTextBoxes(sheet, requiredTags, out List<(TextBox box, List<string> missing)> invalidInfo);

                // Report invalid TextBoxes
                if (invalidInfo.Count > 0)
                {
                    anyValidationError = true;
                    foreach (var (box, missing) in invalidInfo)
                    {
                        Console.WriteLine($"  [Invalid] TextBox at Row={box.UpperLeftRow}, Column={box.UpperLeftColumn} is missing tags: {string.Join(", ", missing)}");
                    }
                }

                // Perform replacements only on valid TextBoxes
                ReplaceTagsInTextBoxes(validTextBoxes, tagReplacements);
            }

            // -----------------------------------------------------------------
            // Save result (only if no validation errors, otherwise abort)
            // -----------------------------------------------------------------
            if (anyValidationError)
            {
                Console.WriteLine("Validation failed – workbook not saved. Please correct the missing tags and retry.");
                return;
            }

            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Checks every TextBox in the worksheet for the presence of all required tags.
        /// Returns the list of TextBoxes that contain all tags.
        /// Also outputs information about TextBoxes that are missing tags.
        /// </summary>
        private static List<TextBox> ValidateTextBoxes(
            Worksheet sheet,
            List<string> requiredTags,
            out List<(TextBox box, List<string> missing)> invalidTextBoxes)
        {
            List<TextBox> valid = new List<TextBox>();
            invalidTextBoxes = new List<(TextBox, List<string>)>();

            // TextBoxes collection is exposed via Worksheet.TextBoxes
            TextBoxCollection textBoxCollection = sheet.TextBoxes;

            for (int i = 0; i < textBoxCollection.Count; i++)
            {
                TextBox tb = textBoxCollection[i];
                string text = tb.Text ?? string.Empty;

                List<string> missingTags = new List<string>();
                foreach (string tag in requiredTags)
                {
                    if (!text.Contains(tag))
                        missingTags.Add(tag);
                }

                if (missingTags.Count == 0)
                {
                    valid.Add(tb);
                }
                else
                {
                    invalidTextBoxes.Add((tb, missingTags));
                }
            }

            return valid;
        }

        /// <summary>
        /// Performs tag replacement on the supplied TextBox list.
        /// </summary>
        private static void ReplaceTagsInTextBoxes(List<TextBox> textBoxes, Dictionary<string, string> replacements)
        {
            foreach (TextBox tb in textBoxes)
            {
                string original = tb.Text ?? string.Empty;
                string updated = original;

                foreach (var kvp in replacements)
                {
                    if (updated.Contains(kvp.Key))
                    {
                        updated = updated.Replace(kvp.Key, kvp.Value);
                    }
                }

                if (!updated.Equals(original))
                {
                    Console.WriteLine($"  [Replace] Updated TextBox at Row={tb.UpperLeftRow}, Column={tb.UpperLeftColumn}");
                    tb.Text = updated;
                }
                else
                {
                    Console.WriteLine($"  [Skip] No tags to replace in TextBox at Row={tb.UpperLeftRow}, Column={tb.UpperLeftColumn}");
                }
            }
        }
    }
}