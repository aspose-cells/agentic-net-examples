// Title: Check for existing Excel form controls before adding a macro button with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# how to detect any form controls in an Excel workbook | verify if worksheet contains checkboxes or comboboxes before assigning a macro button | C# code to inspect Shapes collection for form control types using Aspose.Cells | prevent adding macro button when Excel file already has form controls Aspose.Cells | detect built‑in CheckBox collection in workbook with Aspose.Cells .NET
// Tags: Aspose.Cells form control detection | C# workbook checkbox presence check | Aspose.Cells shape type inspection | macro button insertion after validation | Excel form control existence guard | worksheet shapes analysis Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsFormControlCheck
{
    // The example defines a ContainsFormControls method that scans each worksheet's CheckBoxes collection and Shapes collection for CheckBox or ComboBox objects, returning true when any form control is found. This check is performed before creating a button shape and assigning a macro, ensuring macros are added only to workbooks that do not already contain form controls.
    class Program
    {
        /// <param name="workbook">The workbook to inspect.</param>
        /// <returns>True if at least one form control is found; otherwise false.</returns>
        static bool ContainsFormControls(Workbook workbook)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // 1. Check built‑in CheckBox collection (Excel form controls)
                if (sheet.CheckBoxes != null && sheet.CheckBoxes.Count > 0)
                {
                    Console.WriteLine($"Worksheet \"{sheet.Name}\" contains {sheet.CheckBoxes.Count} CheckBox(es) in the CheckBoxes collection.");
                    return true;
                }

                // 2. Check Shapes collection for CheckBox or ComboBox objects
                if (sheet.Shapes != null && sheet.Shapes.Count > 0)
                {
                    foreach (Shape shape in sheet.Shapes)
                    {
                        if (shape is CheckBox || shape is ComboBox)
                        {
                            Console.WriteLine($"Worksheet \"{sheet.Name}\" contains a form control shape of type {shape.GetType().Name} named \"{shape.Name}\".");
                            return true;
                        }
                    }
                }
            }

            // No form controls found
            return false;
        }

        static void Main(string[] args)
        {
            string workbookPath = "SampleWorkbook.xlsx";
            Workbook workbook = null;

            try
            {
                // Load existing workbook if present; otherwise create a new one.
                if (File.Exists(workbookPath))
                {
                    Console.WriteLine($"Loading existing workbook from \"{workbookPath}\"...");
                    workbook = new Workbook(workbookPath);
                }
                else
                {
                    Console.WriteLine($"File \"{workbookPath}\" not found. Creating a new workbook.");
                    workbook = new Workbook(); // default workbook with one worksheet
                }

                // Determine whether any form controls already exist.
                bool hasControls = ContainsFormControls(workbook);
                Console.WriteLine($"Workbook contains form controls: {hasControls}");

                if (!hasControls)
                {
                    // Safe to add a button and assign a macro.
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "MacroSheet";

                    int upperLeftRow = 2;
                    int upperLeftColumn = 2;
                    int height = 30; // pixels
                    int width = 100; // pixels

                    // AddButton returns a Button object in recent API versions.
                    Button button = sheet.Shapes.AddButton(upperLeftRow, upperLeftColumn, 0, 0, height, width);

                    button.Name = "RunMacroButton";
                    button.Text = "Run Macro";
                    button.Placement = PlacementType.MoveAndSize;
                    button.MacroName = "MyMacro";

                    Console.WriteLine($"Added button \"{button.Name}\" with macro \"{button.MacroName}\" to worksheet \"{sheet.Name}\".");
                }
                else
                {
                    Console.WriteLine("Workbook already contains form controls. Skipping macro assignment.");
                }

                // Save (overwrites if the file already existed)
                workbook.Save(workbookPath);
                Console.WriteLine($"Workbook saved to \"{workbookPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Release native resources
                workbook?.Dispose();
            }
        }
    }
}
