// Title: Add a VBA logging module to multiple Excel workbooks and save them as new XLSM files using Aspose.Cells for .NET
// Common Searches: C# batch add VBA Logger module to Excel files with Aspose.Cells | How to convert XLSX to macro‑enabled XLSM and inject VBA code using Aspose.Cells | Aspose.Cells create or replace VBA module in an existing workbook programmatically | Save an Excel workbook as XLSM after adding a logging macro in C# | Process a list of workbooks and add a logging VBA module with Aspose.Cells .NET
// Tags: add VBA module Aspose.Cells C# | create macro‑enabled XLSM workbook programmatically | batch process Excel workbooks with VBA injection | Aspose.Cells VbaProject module management | convert Excel to XLSM and add logging macro

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AddLoggingModule
{
    // The example iterates over a collection of Excel file paths, loads each workbook with Aspose.Cells, ensures a VBA project exists (creating a temporary XLSM if needed), adds or overwrites a procedural VBA module named "Logger" containing a simple logging routine, and saves the result as a new macro‑enabled XLSM file with a "_logged" suffix, handling missing files and exceptions.
    class Program
    {
        /// <param name="args">Command‑line arguments (optional). If supplied, each argument is treated as a path to an existing workbook.</param>
        static void Main(string[] args)
        {
            // Prepare a list of workbook file paths.
            // If command‑line arguments are provided, use them; otherwise use a hard‑coded example list.
            List<string> workbookPaths = new List<string>();
            if (args != null && args.Length > 0)
            {
                workbookPaths.AddRange(args);
            }
            else
            {
                // Example files – adjust these paths to point to real files on your machine.
                workbookPaths.Add(@"C:\Temp\Sample1.xlsx");
                workbookPaths.Add(@"C:\Temp\Sample2.xls");
                workbookPaths.Add(@"C:\Temp\Sample3.xlsm"); // already macro‑enabled
            }

            // Process each workbook.
            foreach (string inputPath in workbookPaths)
            {
                try
                {
                    if (!File.Exists(inputPath))
                    {
                        Console.WriteLine($"[ERROR] File not found: {inputPath}");
                        continue;
                    }

                    Console.WriteLine($"Processing workbook: {inputPath}");

                    // Load the workbook. Aspose.Cells automatically detects the format.
                    Workbook workbook = new Workbook(inputPath);

                    // Ensure the workbook has a VBA project.
                    // If the workbook is not macro‑enabled, we must first save it as XLSM to create a VBA container.
                    bool needsMacroEnable = workbook.VbaProject == null || workbook.VbaProject.Modules.Count == 0;
                    if (needsMacroEnable)
                    {
                        // Save temporarily as XLSM to create a VBA project container.
                        string tempMacroPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xlsm");
                        workbook.Save(tempMacroPath, SaveFormat.Xlsm);
                        workbook = new Workbook(tempMacroPath);
                        File.Delete(tempMacroPath);
                        Console.WriteLine("Created VBA project container for non‑macro workbook.");
                    }

                    // Add (or replace) a logging VBA module.
                    const string loggerModuleName = "Logger";
                    VbaModule loggerModule = GetOrCreateModule(workbook.VbaProject, loggerModuleName);
                    loggerModule.Codes = GetLoggerVbaCode();

                    // Determine output file name – same directory, same base name, suffix "_logged.xlsm".
                    string directory = Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory;
                    string baseName = Path.GetFileNameWithoutExtension(inputPath);
                    string outputPath = Path.Combine(directory, $"{baseName}_logged.xlsm");

                    // Save as macro‑enabled workbook.
                    workbook.Save(outputPath, SaveFormat.Xlsm);
                    Console.WriteLine($"Saved workbook with logging module to: {outputPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[EXCEPTION] Failed to process '{inputPath}'. Message: {ex.Message}");
                    Console.WriteLine(ex.StackTrace);
                }
            }

            Console.WriteLine("Processing completed.");
        }

        /// <summary>
        /// Retrieves an existing VBA module by name or creates a new procedural module if it does not exist.
        /// </summary>
        /// <param name="project">The VBA project of the workbook.</param>
        /// <param name="moduleName">Desired module name.</param>
        /// <returns>The VbaModule instance ready for code injection.</returns>
        private static VbaModule GetOrCreateModule(VbaProject project, string moduleName)
        {
            // Search for an existing module with the same name.
            foreach (VbaModule existing in project.Modules)
            {
                if (string.Equals(existing.Name, moduleName, StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine($"Found existing module '{moduleName}'. It will be overwritten.");
                    return existing;
                }
            }

            // No existing module – create a new procedural module.
            int index = project.Modules.Add(VbaModuleType.Procedural, moduleName);
            Console.WriteLine($"Created new module '{moduleName}' at index {index}.");
            return project.Modules[index];
        }

        /// <summary>
        /// Returns the VBA source code for a simple logging utility.
        /// The code defines a public Sub LogMessage that writes the supplied text to a hidden sheet named "Log".
        /// </summary>
        /// <returns>VBA source code as a string.</returns>
        private static string GetLoggerVbaCode()
        {
            return @"
Public Sub LogMessage(msg As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(""Log"")
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = ""Log""
        ws.Visible = xlSheetVeryHidden
    End If
    On Error GoTo 0

    Dim nextRow As Long
    nextRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If nextRow < 2 Then nextRow = 2
    ws.Cells(nextRow, 1).Value = Now
    ws.Cells(nextRow, 2).Value = msg
End Sub
".Trim();
        }
    }
}
