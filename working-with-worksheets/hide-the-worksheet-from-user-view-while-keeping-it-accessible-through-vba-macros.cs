using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace HideWorksheetWithVba
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook with macro-enabled format (XLSM)
                Workbook workbook = new Workbook(FileFormatType.Xlsm);

                // Add a new worksheet that will be hidden
                int hiddenSheetIndex = workbook.Worksheets.Add();
                Worksheet hiddenSheet = workbook.Worksheets[hiddenSheetIndex];
                hiddenSheet.Name = "HiddenSheet";

                // Populate some data in the hidden worksheet
                hiddenSheet.Cells["A1"].PutValue("Secret Value");
                hiddenSheet.Cells["A2"].PutValue(12345);

                // Hide the worksheet from the UI (user view)
                hiddenSheet.IsVisible = false;

                // Ensure the workbook has a VBA project (created automatically for XLSM)
                VbaProject vbaProject = workbook.VbaProject;

                // Add a standard VBA module (use Class type which is supported in all versions)
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "MacroModule");
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];

                // VBA code that reads a cell from the hidden sheet and shows it in a message box
                vbaModule.Codes =
@"Sub ShowHiddenData()
    Dim hiddenValue As Variant
    hiddenValue = ThisWorkbook.Worksheets(""HiddenSheet"").Range(""A1"").Value
    MsgBox ""The hidden value is: "" & hiddenValue
End Sub";

                // Determine output path and ensure the directory exists
                string outputPath = Path.Combine(Environment.CurrentDirectory, "HiddenSheetDemo.xlsm");
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as a macro-enabled file
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
                Console.WriteLine("The worksheet 'HiddenSheet' is hidden from the user interface.");
                Console.WriteLine("You can run the VBA macro 'ShowHiddenData' to access data on the hidden sheet.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}