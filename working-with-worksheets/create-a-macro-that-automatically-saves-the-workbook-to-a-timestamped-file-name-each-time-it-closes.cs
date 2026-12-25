using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsMacroSaveOnClose
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path where the final workbook will be saved
                string outputPath = "MacroEnabledWorkbook.xlsm";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook (empty workbook with one worksheet)
                Workbook workbook = new Workbook();

                // Access the VBA project of the workbook
                VbaProject vbaProject = workbook.VbaProject;

                // Get or create the ThisWorkbook (document) module
                VbaModule vbaModule;
                if (vbaProject.Modules.Count > 0)
                {
                    // Use the existing module (typically ThisWorkbook)
                    vbaModule = vbaProject.Modules[0];
                }
                else
                {
                    // Add a new document module named ThisWorkbook
                    int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Document, "ThisWorkbook");
                    vbaModule = vbaProject.Modules[moduleIndex];
                }

                // VBA code that runs when the workbook is about to close.
                // It creates a timestamped copy of the workbook in the same folder.
                string vbaCode = @"
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Dim ts As String
    ts = Format(Now, ""yyyyMMdd_HHmmss"")
    Dim newFile As String
    newFile = ThisWorkbook.Path & ""\Backup_"" & ts & "".xlsm""
    ThisWorkbook.SaveCopyAs newFile
End Sub
";

                // Assign the code to the module
                vbaModule.Codes = vbaCode;

                // Save the workbook as a macro‑enabled file (XLSM)
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook with auto‑save macro has been created: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}