// Title: Rename an Excel form control button while preserving its macro reference using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# rename form control button without losing macro | preserve macro assignment when changing Excel button name with Aspose.Cells | C# code to change button shape name and keep MacroName in .xlsx | how to keep macro reference after renaming a Forms control button in Excel using Aspose.Cells | update Excel button name programmatically while retaining linked macro in C# | Aspose.Cells rename button shape macro retention example
// Tags: rename form control button Aspose.Cells | preserve macro reference Excel button C# | Aspose.Cells button shape macro handling | modify button name in .xlsx using Aspose.Cells | C# Aspose.Cells shape rename macro preservation | Excel form control macro retention Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace RenameFormControlButton
{
    // The example loads an Excel workbook with Aspose.Cells, locates the first form control button on the first worksheet, saves its MacroName, changes the button's Name, reassigns the original MacroName to ensure it remains unchanged, and saves the modified workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (can be passed as command‑line arguments)
            string inputPath = args.Length > 0 ? args[0] : "InputWithButton.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "RenamedButton.xlsx";

            // Verify that the input file exists
            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook that contains the form control button
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0]; // assuming the button is on the first sheet

                // Find the first button (Forms control) on the worksheet
                Button targetButton = null;
                foreach (Shape shape in worksheet.Shapes)
                {
                    // The Button class derives from Shape; use 'as' to test the actual type
                    targetButton = shape as Button;
                    if (targetButton != null)
                    {
                        // Optionally, you can add extra checks such as matching an existing name
                        break;
                    }
                }

                if (targetButton == null)
                {
                    Console.WriteLine("No form control button was found on the worksheet.");
                    return;
                }

                // Preserve the macro reference
                string originalMacro = targetButton.MacroName;

                // Output current state
                Console.WriteLine($"Original button name : {targetButton.Name}");
                Console.WriteLine($"Original macro name  : {originalMacro}");

                // Rename the button
                string newButtonName = "MyRenamedButton";
                targetButton.Name = newButtonName;

                // Re‑assign the macro name to guarantee it is unchanged
                targetButton.MacroName = originalMacro;

                // Output new state
                Console.WriteLine($"Button renamed to    : {targetButton.Name}");
                Console.WriteLine($"Macro name after rename (should be unchanged) : {targetButton.MacroName}");

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
