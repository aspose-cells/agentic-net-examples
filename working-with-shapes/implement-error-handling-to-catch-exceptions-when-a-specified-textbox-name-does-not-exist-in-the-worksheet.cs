using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsTextBoxDemo
{
    class Program
    {
        /// <summary>
        /// Retrieves a TextBox from the specified worksheet by its name.
        /// Throws a KeyNotFoundException if the TextBox does not exist.
        /// </summary>
        /// <param name="worksheet">The worksheet containing the TextBox collection.</param>
        /// <param name="textboxName">The name of the TextBox to locate.</param>
        /// <returns>The matching TextBox instance.</returns>
        private static TextBox GetTextBoxByName(Worksheet worksheet, string textboxName)
        {
            if (worksheet == null) throw new ArgumentNullException(nameof(worksheet));
            if (string.IsNullOrEmpty(textboxName)) throw new ArgumentException("Textbox name cannot be null or empty.", nameof(textboxName));

            // Iterate through the TextBox collection and compare the Name property.
            foreach (TextBox tb in worksheet.TextBoxes)
            {
                // Shape (base class) exposes the Name property.
                if (tb.Name.Equals(textboxName, StringComparison.OrdinalIgnoreCase))
                {
                    return tb;
                }
            }

            // If we reach this point, the TextBox was not found.
            throw new KeyNotFoundException($"TextBox with name \"{textboxName}\" does not exist in worksheet \"{worksheet.Name}\".");
        }

        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If a path is supplied via command‑line arguments, use it; otherwise create a temporary workbook.
            string inputFile = args.Length > 0 ? args[0] : null;
            string outputFile = "ResultWorkbook.xlsx";

            Workbook workbook;
            Worksheet sheet;

            if (!string.IsNullOrEmpty(inputFile))
            {
                // Load an existing workbook.
                try
                {
                    workbook = new Workbook(inputFile);
                    sheet = workbook.Worksheets[0];
                    Console.WriteLine($"Loaded workbook \"{inputFile}\" successfully.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook \"{inputFile}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a new workbook and add a sample TextBox.
                workbook = new Workbook();
                sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // Add a TextBox at row 2, column 2 with width 200 and height 100.
                int tbIndex = sheet.TextBoxes.Add(2, 2, 200, 100);
                TextBox sampleBox = sheet.TextBoxes[tbIndex];
                sampleBox.Name = "SampleBox";
                sampleBox.Text = "This is a sample TextBox.";
                sampleBox.Font.Size = 12;
                sampleBox.Font.Color = System.Drawing.Color.DarkBlue;
                Console.WriteLine("Created a new workbook with a TextBox named \"SampleBox\".");
            }

            // The name we will search for. Change this to test both existing and non‑existing cases.
            string targetName = "NonExistentBox";

            try
            {
                TextBox targetBox = GetTextBoxByName(sheet, targetName);
                // If we reach here, the TextBox exists – demonstrate a simple modification.
                targetBox.Text += " - Updated";
                Console.WriteLine($"TextBox \"{targetName}\" found and updated.");
            }
            catch (KeyNotFoundException knfEx)
            {
                // Specific handling for missing TextBox.
                Console.WriteLine($"Error: {knfEx.Message}");
            }
            catch (Exception ex)
            {
                // General exception handling for any other unexpected errors.
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }

            // Save the workbook to demonstrate that processing continues even after the error.
            try
            {
                workbook.Save(outputFile);
                Console.WriteLine($"Workbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}