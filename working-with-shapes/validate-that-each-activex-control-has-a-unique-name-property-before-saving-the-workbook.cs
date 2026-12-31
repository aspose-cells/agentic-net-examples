using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.ActiveXControls;

namespace ActiveXControlNameValidator
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// </summary>
        /// <param name="args">
        /// Optional command‑line arguments.
        /// args[0] – path to an existing workbook to validate.
        /// args[1] – path where the validated workbook should be saved.
        /// If no arguments are supplied a workbook is created in‑memory with sample controls.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                Workbook workbook;
                string outputPath;

                if (args.Length >= 2)
                {
                    // Load workbook supplied by the user, but ensure the file exists.
                    string inputPath = args[0];
                    outputPath = args[1];

                    if (!File.Exists(inputPath))
                    {
                        Console.Error.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook instead.");
                        workbook = CreateSampleWorkbook();
                        outputPath = "ValidatedWorkbook.xlsx";
                    }
                    else
                    {
                        workbook = new Workbook(inputPath);
                    }
                }
                else
                {
                    // Create a sample workbook with a few ActiveX controls.
                    workbook = CreateSampleWorkbook();
                    outputPath = "ValidatedWorkbook.xlsx";
                }

                // Perform validation (duplicates will be renamed automatically).
                ValidateActiveXControlNames(workbook);

                // Save the workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Environment.Exit(1);
            }
        }

        /// <summary>
        /// Creates a sample workbook containing several ActiveX controls,
        /// deliberately inserting a duplicate name to demonstrate validation.
        /// </summary>
        /// <returns>A Workbook instance with sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // First ActiveX CheckBox
            Shape shape1 = ws.Shapes.AddActiveXControl(
                ControlType.CheckBox,   // type
                1, 0,                  // topRow, top offset (pixels)
                1, 0,                  // leftColumn, left offset (pixels)
                100, 30);              // width, height (pixels)
            shape1.Name = "CheckBox_A";

            // Second ActiveX CommandButton
            Shape shape2 = ws.Shapes.AddActiveXControl(
                ControlType.CommandButton,
                3, 0,
                1, 0,
                120, 30);
            shape2.Name = "CommandButton_B";

            // Third ActiveX CheckBox with a duplicate name (should be renamed by validator)
            Shape shape3 = ws.Shapes.AddActiveXControl(
                ControlType.CheckBox,
                5, 0,
                1, 0,
                100, 30);
            shape3.Name = "CheckBox_A"; // Duplicate name

            // Optionally set some properties on the controls
            if (shape1.ActiveXControl is CheckBoxActiveXControl cb1)
                cb1.Caption = "Option 1";

            if (shape2.ActiveXControl is CommandButtonActiveXControl btn)
                btn.Caption = "Run";

            if (shape3.ActiveXControl is CheckBoxActiveXControl cb3)
                cb3.Caption = "Option 2";

            return wb;
        }

        /// <summary>
        /// Ensures that every ActiveX control in the workbook has a unique Name.
        /// Duplicate names are automatically renamed to keep the workbook valid.
        /// </summary>
        /// <param name="workbook">The workbook to validate.</param>
        private static void ValidateActiveXControlNames(Workbook workbook)
        {
            // Tracks names that have already been used (case‑insensitive).
            var nameMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            foreach (Worksheet ws in workbook.Worksheets)
            {
                ShapeCollection shapes = ws.Shapes;

                for (int i = 0; i < shapes.Count; i++)
                {
                    Shape shape = shapes[i];

                    // Skip shapes without an ActiveX control.
                    if (shape.ActiveXControl == null)
                        continue;

                    string controlName = shape.Name;

                    // If the name is null/empty, generate a default one.
                    if (string.IsNullOrWhiteSpace(controlName))
                    {
                        controlName = $"Control_{ws.Name}_{i}";
                        shape.Name = controlName;
                    }

                    // If the name already exists, generate a unique variant.
                    if (nameMap.ContainsKey(controlName))
                    {
                        int suffix = 1;
                        string newName;
                        do
                        {
                            newName = $"{controlName}_{suffix}";
                            suffix++;
                        } while (nameMap.ContainsKey(newName));

                        Console.WriteLine($"Duplicate name \"{controlName}\" found at worksheet \"{ws.Name}\", shape index {i}. Renaming to \"{newName}\".");
                        shape.Name = newName;
                        controlName = newName;
                    }

                    // Record the (now unique) name.
                    nameMap[controlName] = $"worksheet \"{ws.Name}\", shape index {i}";
                }
            }

            Console.WriteLine("Validation completed: all ActiveX controls now have unique names.");
        }
    }
}