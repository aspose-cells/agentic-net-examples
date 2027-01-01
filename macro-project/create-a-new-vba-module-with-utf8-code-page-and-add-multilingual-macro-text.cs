// Title: Create a macro‑enabled .xlsm workbook with a UTF‑8 VBA module that shows a multilingual message using Aspose.Cells for .NET (C#)
// Common Searches: how to set VBA project encoding to UTF-8 with Aspose.Cells in C# | add a procedural VBA module containing multilingual text using Aspose.Cells | save a workbook as .xlsm with UTF-8 VBA code programmatically in .NET | create a multilingual message box macro in a VBA project with Aspose.Cells | generate a macro‑enabled Excel file with UTF-8 VBA module via C#
// Tags: Aspose.Cells set VBA project UTF-8 encoding | add procedural VBA module Aspose.Cells | multilingual VBA macro message box Aspose.Cells | save workbook as macro-enabled Xlsm C# | UTF-8 VBA code in .NET Excel file

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaUtf8Demo
{
    // The C# example creates a new workbook, configures the VBA project's encoding to UTF‑8, adds a procedural module named "MultiLangModule" with a macro that displays English, Chinese, Arabic, and Russian text, and saves the file as a macro‑enabled .xlsm workbook on the desktop.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default is .xlsx)
                Workbook workbook = new Workbook();

                // Access the VBA project (it is created automatically for a new workbook)
                VbaProject vbaProject = workbook.VbaProject;

                // Set the VBA project encoding to UTF‑8 so that multilingual text is stored correctly
                vbaProject.Encoding = Encoding.UTF8;

                // Add a new standard module (Procedural type) named "MultiLangModule"
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "MultiLangModule");
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];

                // Build multilingual VBA macro code.
                // The macro simply shows a message box with text in several languages.
                StringBuilder macroBuilder = new StringBuilder();

                macroBuilder.AppendLine("Sub ShowMultiLangMessage()");
                macroBuilder.AppendLine("    Dim msg As String");
                macroBuilder.AppendLine("    msg = \"Hello (English)\" & vbCrLf & _");
                macroBuilder.AppendLine("          \"你好 (Chinese)\" & vbCrLf & _");
                macroBuilder.AppendLine("          \"مرحبا (Arabic)\" & vbCrLf & _");
                macroBuilder.AppendLine("          \"Привет (Russian)\"");
                macroBuilder.AppendLine("    MsgBox msg, vbInformation, \"Multilingual Message\"");
                macroBuilder.AppendLine("End Sub");

                // Assign the macro code to the module
                vbaModule.Codes = macroBuilder.ToString();

                // Determine an output path (Desktop folder for easy access)
                string desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                string outputPath = Path.Combine(desktop, "MultiLangVbaDemo.xlsm");

                // Save the workbook as a macro‑enabled file
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook with UTF‑8 VBA module saved successfully to:");
                Console.WriteLine(outputPath);
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred while creating the VBA module:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
