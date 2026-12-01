// Title: Add a UTF-8 encoded procedural VBA module with multilingual message macro to an Xlsm workbook using Aspose.Cells for .NET
// Common Searches: how to set VBA project encoding to UTF-8 with Aspose.Cells in C# | create a procedural VBA module that displays multilingual text in an Excel macro-enabled file using Aspose.Cells | save a workbook with a VBA module showing a multilingual message box via Aspose.Cells .NET | add a new VBA module named MultiLangModule to a fresh workbook programmatically with Aspose.Cells | generate an Xlsm file containing UTF-8 VBA code using C# and Aspose.Cells
// Tags: VbaProject encoding UTF-8 Aspose.Cells | add procedural VBA module C# | multilingual VBA macro Excel Xlsm | macro-enabled workbook generation Aspose.Cells | C# create VBA module programmatically

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaModuleDemo
{
    // The sample creates an empty workbook, accesses its automatically created VBA project, sets the project encoding to UTF-8, adds a procedural VBA module named "MultiLangModule", injects a macro that shows a message box with English, Chinese, Arabic, and Russian text, and saves the file as a macro‑enabled .xlsm workbook on the desktop.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty)
                Workbook workbook = new Workbook();

                // Access the VBA project (it is created automatically for a new workbook)
                VbaProject vbaProject = workbook.VbaProject;

                // Set the VBA project encoding to UTF‑8 to support multilingual text
                vbaProject.Encoding = Encoding.UTF8;

                // Add a new standard module (Procedural type) named "MultiLangModule"
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "MultiLangModule");
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];

                // Prepare multilingual VBA macro code.
                // The macro simply shows a message box with text in several languages.
                string macroCode = @"
Sub ShowMultiLangMessage()
    Dim msg As String
    msg = ""English: Hello!"" & vbCrLf & _
          ""中文: 你好！"" & vbCrLf & _
          ""العربية: مرحبا!"" & vbCrLf & _
          ""Русский: Привет!""
    MsgBox msg, vbInformation, ""Multilingual Message""
End Sub
";

                // Assign the code to the module
                vbaModule.Codes = macroCode;

                // Define output path (desktop for easy access)
                string desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                string outputPath = Path.Combine(desktop, "MultiLangVbaModule.xlsm");

                // Save the workbook as a macro‑enabled file
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook with VBA module saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the VBA module:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
