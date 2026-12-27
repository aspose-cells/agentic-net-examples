using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.Drawing;

namespace AsposeCellsVbaFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            string outputPath = "MacroWithFrozenRows.xlsm";

            try
            {
                // Create a new workbook (default has one worksheet)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // ------------------------------------------------------------
                // 1. Embed a VBA macro project
                // ------------------------------------------------------------
                // Access the VBA project (it exists by default for a new workbook)
                VbaProject vbaProject = workbook.VbaProject;
                vbaProject.Name = "DemoVbaProject";
                vbaProject.Encoding = Encoding.UTF8;

                // Add a standard module that will contain the macro code
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "DemoModule");
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];

                // Macro code: a simple sub that shows a message box
                string macroCode =
                    "Sub ButtonClick()\r\n" +
                    "    MsgBox \"Button clicked!\"\r\n" +
                    "End Sub";

                vbaModule.Codes = macroCode;

                // ------------------------------------------------------------
                // 2. Insert a button (Form Control) and assign the macro
                // ------------------------------------------------------------
                try
                {
                    // Add a button shape positioned in rows 0‑1 and columns 0‑1
                    // Parameters: upperLeftRow, upperLeftColumn, lowerRightRow, lowerRightColumn, height, width
                    Button button = sheet.Shapes.AddButton(0, 0, 1, 1, 30, 100);
                    button.Name = "MacroButton";
                    button.AlternativeText = "Run Macro";
                    // Assign the macro defined above using the correct property
                    button.MacroName = "ButtonClick";
                    // Optional: set button caption
                    button.Text = "Click Me";
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error creating button: " + ex.Message);
                }

                // ------------------------------------------------------------
                // 3. Freeze rows that contain the macro button
                // ------------------------------------------------------------
                // Freeze rows 0‑1 (first two rows). Use the 4‑parameter overload for compatibility.
                sheet.FreezePanes(2, 0, 2, 0);

                // ------------------------------------------------------------
                // 4. Save the workbook as a macro‑enabled file
                // ------------------------------------------------------------
                // Ensure the output directory exists
                string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The macro button is placed in the frozen top rows and remains accessible.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}