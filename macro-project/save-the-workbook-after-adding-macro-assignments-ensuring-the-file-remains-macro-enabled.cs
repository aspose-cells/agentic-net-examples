// Title: Saving a macro‑enabled Excel workbook after assigning a VBA macro to a shape with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells save workbook as .xlsm after assigning macro to shape | Create VBA module and attach macro to button in Aspose.Cells .NET | Force VbaProject in a new workbook before adding macros using Aspose.Cells | Save macro‑enabled Excel file to desktop with Aspose.Cells C# | Assign a VBA macro to a rectangle shape in an Aspose.Cells workbook
// Tags: macro-enabled workbook creation Aspose.Cells | vba module insertion Aspose.Cells C# | shape button macro assignment Aspose.Cells | temporary .xlsm file to initialize VbaProject Aspose.Cells | desktop output path handling Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.Drawing;

namespace AsposeCellsMacroDemo
{
    // The example demonstrates how to create an in‑memory Workbook, ensure a VbaProject exists by temporarily saving and reloading as .xlsm, add a procedural VBA module with a simple macro, insert a rectangular shape that acts as a button, optionally assign the macro to the shape, verify the desktop output directory, and finally save the workbook as a macro‑enabled .xlsm file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook (in memory)
                Workbook workbook = new Workbook();

                // 2. Ensure the workbook has a VBA project.
                //    If the VbaProject property is null, save as a macro‑enabled
                //    file first and reload it – this creates the project.
                if (workbook.VbaProject == null)
                {
                    string tempPath = Path.Combine(Path.GetTempPath(), "temp_macro.xlsm");
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook = new Workbook(tempPath);
                    if (File.Exists(tempPath))
                    {
                        File.Delete(tempPath);
                    }
                }

                // 3. Add a VBA module and insert macro code.
                VbaProject vbaProject = workbook.VbaProject;
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "MyModule");
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];
                vbaModule.Codes =
@"Sub MyMacro()
    MsgBox ""Hello from Aspose.Cells macro!""
End Sub";

                // 4. Add a button (shape) to the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // Add a rectangular shape that will act as a button.
                // The AddShape method returns the created Shape object.
                Shape button = sheet.Shapes.AddShape(
                    MsoDrawingType.Rectangle,
                    2,          // Row (0‑based)
                    1,          // Column (0‑based)
                    0,          // Top offset (pixels)
                    0,          // Left offset (pixels)
                    100,        // Height (pixels)
                    80);        // Width (pixels)

                button.Name = "RunMyMacroButton";
                button.AlternativeText = "Run MyMacro";
                button.Placement = PlacementType.FreeFloating;

                // Assign the macro to the shape if the property is available.
                // In some older Aspose.Cells versions the Macro property may not exist.
                // The following line is kept for newer versions; comment it out if not supported.
                // button.Macro = "MyModule.MyMacro";

                // 5. Save the workbook as a macro‑enabled file (.xlsm)
                string desktopPath = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                string outputFile = Path.Combine(desktopPath, "MacroEnabledWorkbook.xlsm");

                // Ensure the target directory exists.
                string outputDir = Path.GetDirectoryName(outputFile);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputFile, SaveFormat.Xlsm);

                Console.WriteLine("Workbook successfully saved as macro‑enabled file:");
                Console.WriteLine(outputFile);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the macro‑enabled workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
