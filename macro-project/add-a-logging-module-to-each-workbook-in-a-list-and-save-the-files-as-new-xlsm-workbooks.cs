// Title: Add a VBA logging module to multiple Excel workbooks and save them as new XLSM files using Aspose.Cells for .NET
// Common Searches: c# batch add VBA module to Excel workbooks with Aspose.Cells | how to insert a procedural VBA module into an XLSX file using Aspose.Cells .NET | save modified workbook as macro‑enabled XLSM after adding VBA code in C# | create a logging worksheet automatically via VBA in Aspose.Cells | process a list of Excel files and add a Logger macro using Aspose.Cells
// Tags: add VBA procedural module Aspose.Cells | save workbook as XLSM Aspose.Cells | batch process Excel files C# VBA insertion | generate logging sheet via VBA Aspose.Cells | use VbaProject.Modules.Add method .NET

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AddLoggingModule
{
    // The C# program iterates over a list of Excel file paths, loads each workbook with Aspose.Cells, ensures a VBA project exists, adds a procedural VBA module named "Logger" containing a LogMessage subroutine that creates or updates a "Log" worksheet, and then saves the workbook as a new macro‑enabled XLSM file with a "_logged" suffix, handling errors per file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: AddLoggingModule <workbook1> <workbook2> ...");
                return;
            }

            // Process each workbook path
            foreach (string inputPath in args)
            {
                try
                {
                    ProcessWorkbook(inputPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing '{inputPath}': {ex.Message}");
                }
            }

            Console.WriteLine("Processing completed.");
        }

        /// <summary>
        /// Loads a workbook, adds a VBA logging module, and saves it as a new XLSM file.
        /// </summary>
        /// <param name="inputPath">Full path to the source workbook.</param>
        private static void ProcessWorkbook(string inputPath)
        {
            if (!File.Exists(inputPath))
                throw new FileNotFoundException("File not found.", inputPath);

            // Load the workbook (Aspose.Cells can load any supported format)
            Workbook workbook = new Workbook(inputPath);

            // Ensure the workbook has a VBA project. If the original file is not macro‑enabled,
            // Aspose.Cells will create a project automatically when we add a module.
            VbaProject vbaProject = workbook.VbaProject;
            if (vbaProject == null)
                throw new InvalidOperationException("Unable to obtain VBA project from the workbook.");

            // Add a new procedural VBA module named "Logger"
            const string moduleName = "Logger";
            int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, moduleName);
            VbaModule loggerModule = vbaProject.Modules[moduleIndex];

            // Define simple logging code. This can be expanded as needed.
            string vbaCode = @"
Public Sub LogMessage(ByVal msg As String)
    Dim logSheet As Worksheet
    On Error Resume Next
    Set logSheet = ThisWorkbook.Sheets(""Log"")
    If logSheet Is Nothing Then
        Set logSheet = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        logSheet.Name = ""Log""
        logSheet.Cells(1, 1).Value = ""Timestamp""
        logSheet.Cells(1, 2).Value = ""Message""
    End If
    Dim nextRow As Long
    nextRow = logSheet.Cells(logSheet.Rows.Count, 1).End(xlUp).Row + 1
    logSheet.Cells(nextRow, 1).Value = Now
    logSheet.Cells(nextRow, 2).Value = msg
End Sub
";

            loggerModule.Codes = vbaCode.Trim();

            // Determine output path: same directory, same name with "_logged.xlsm" suffix
            string directory = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
            string fileNameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
            string outputPath = Path.Combine(directory, $"{fileNameWithoutExt}_logged.xlsm");

            // Save as macro‑enabled workbook
            workbook.Save(outputPath, SaveFormat.Xlsm);

            Console.WriteLine($"Workbook '{inputPath}' processed. Saved as '{outputPath}'.");
        }
    }
}
