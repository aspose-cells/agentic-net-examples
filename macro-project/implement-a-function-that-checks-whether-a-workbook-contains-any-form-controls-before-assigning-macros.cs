// Title: Detect form controls in an Excel workbook and assign a macro to each control using Aspose.Cells for .NET (C#)
// Common Searches: how to detect form controls in an Excel file with Aspose.Cells C# | assign a macro to all checkboxes, comboboxes, and buttons using Aspose.Cells .NET | check if a workbook contains any form controls before adding macros with Aspose.Cells | iterate through worksheet shapes to find controls in Aspose.Cells C# example
// Tags: detect form controls Aspose.Cells C# | assign macro to Excel controls Aspose.Cells | check for checkboxes Aspose.Cells workbook | iterate worksheet shapes Aspose.Cells | macro assignment to form controls .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsFormControlDemo
{
    // Loads an Excel workbook, scans each worksheet for form controls (CheckBox, ComboBox, Button) via the CheckBoxes collection and Shapes collection, assigns a specified macro name to every discovered control, and saves the updated workbook.
    class Program
    {
        /// <param name="args">
        /// args[0] - path to the source workbook (e.g., "input.xlsx")
        /// args[1] - path where the workbook with assigned macros will be saved (e.g., "output.xlsx")
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsFormControlDemo.exe <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Check if any form controls exist
                bool hasControls = WorkbookHasFormControls(workbook);
                Console.WriteLine($"Workbook contains form controls: {hasControls}");

                if (hasControls)
                {
                    // Assign a sample macro to each control
                    AssignMacroToControls(workbook, "SampleMacro()");
                    Console.WriteLine("Macro \"SampleMacro()\" assigned to all form controls.");
                }
                else
                {
                    Console.WriteLine("No form controls found – no macro assignment performed.");
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Determines whether the supplied workbook contains any form controls
        /// (checkboxes, comboboxes, buttons, etc.) on any worksheet.
        /// </summary>
        /// <param name="workbook">The workbook to inspect.</param>
        /// <returns>True if at least one form control is present; otherwise false.</returns>
        private static bool WorkbookHasFormControls(Workbook workbook)
        {
            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // 1. Check the native CheckBox collection (Aspose.Cells.Drawing.CheckBox)
                if (sheet.CheckBoxes != null && sheet.CheckBoxes.Count > 0)
                {
                    return true;
                }

                // 2. Examine the Shapes collection for any control shapes
                //    (CheckBox, ComboBox, Button, etc.) – they all derive from Shape.
                foreach (Shape shape in sheet.Shapes)
                {
                    // The Shape class does not expose a direct "IsFormControl" flag,
                    // so we rely on type checking against known control types.
                    if (shape is CheckBox || shape is ComboBox || shape is Button)
                    {
                        return true;
                    }
                }
            }

            // No controls found
            return false;
        }

        /// <summary>
        /// Assigns the specified macro name to every form control found in the workbook.
        /// </summary>
        /// <param name="workbook">The workbook whose controls will receive the macro.</param>
        /// <param name="macroName">The macro name to assign (e.g., "MyMacro()").</param>
        private static void AssignMacroToControls(Workbook workbook, string macroName)
        {
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Assign macro to CheckBoxes in the dedicated collection
                if (sheet.CheckBoxes != null)
                {
                    foreach (CheckBox cb in sheet.CheckBoxes)
                    {
                        // The CheckBox class inherits from Shape, therefore it has the MacroName property.
                        cb.MacroName = macroName;
                    }
                }

                // Assign macro to control shapes (CheckBox, ComboBox, Button)
                foreach (Shape shape in sheet.Shapes)
                {
                    if (shape is CheckBox cbShape)
                    {
                        cbShape.MacroName = macroName;
                    }
                    else if (shape is ComboBox comboShape)
                    {
                        comboShape.MacroName = macroName;
                    }
                    else if (shape is Button buttonShape)
                    {
                        buttonShape.MacroName = macroName;
                    }
                }
            }
        }
    }
}
