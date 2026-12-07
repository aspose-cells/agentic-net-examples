// Title: Batch assign a macro to every button shape in multiple XLSM workbooks using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells assign macro to all button controls in a folder of .xlsm files | How to set the MacroName property for buttons across multiple macro‑enabled Excel workbooks with Aspose.Cells | Iterate through worksheets and shapes to update button macros in batch using Aspose.Cells .NET | Automate macro assignment to Excel button objects in many XLSM files via C# | Aspose.Cells bulk update button macro names in macro‑enabled workbooks
// Tags: batch macro assignment to Excel button shapes Aspose.Cells | C# iterate worksheets and shapes Aspose.Cells | update Button.MacroName property XLSM | process multiple macro-enabled workbooks .NET | assign macro to button controls Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AssignMacroToButtons
{
    // The C# program scans a specified directory for .xlsm files, loads each workbook with Aspose.Cells, iterates through all worksheets and their shapes, identifies Button objects, assigns a predefined macro name to every button, and saves the workbooks back in macro‑enabled format.
    class Program
    {
        private const string MacroNameToAssign = "MyMacro()";

        static void Main(string[] args)
        {
            // Determine the folder containing the XLSM files.
            // If a folder path is supplied as the first argument, use it; otherwise, use the current directory.
            string folderPath = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: The directory \"{folderPath}\" does not exist.");
                return;
            }

            // Get all .xlsm files in the directory (non‑recursive).
            string[] xlsmFiles = Directory.GetFiles(folderPath, "*.xlsm", SearchOption.TopDirectoryOnly);

            if (xlsmFiles.Length == 0)
            {
                Console.WriteLine($"No XLSM files found in \"{folderPath}\".");
                return;
            }

            Console.WriteLine($"Found {xlsmFiles.Length} XLSM file(s) in \"{folderPath}\".");
            Console.WriteLine();

            foreach (string filePath in xlsmFiles)
            {
                Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");
                try
                {
                    // Load the workbook. Aspose.Cells automatically detects the macro‑enabled format.
                    Workbook workbook = new Workbook(filePath);

                    // Iterate through each worksheet.
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // Iterate through each shape on the worksheet.
                        foreach (Shape shape in sheet.Shapes)
                        {
                            // The Button class derives from Shape. Use 'as' to test the type.
                            if (shape is Button button)
                            {
                                // Assign the macro name.
                                button.MacroName = MacroNameToAssign;
                                Console.WriteLine($"  Assigned macro to button \"{button.Name}\" on sheet \"{sheet.Name}\".");
                            }
                        }
                    }

                    // Overwrite the original file with the updated workbook.
                    workbook.Save(filePath, SaveFormat.Xlsm);
                    Console.WriteLine("  Save successful.\n");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Failed to process \"{Path.GetFileName(filePath)}\": {ex.Message}\n");
                }
            }

            Console.WriteLine("Processing completed.");
        }
    }
}
