// Title: Batch add a Workbook_BeforePrint VBA macro to .xlsm workbooks using Aspose.Cells for .NET
// Common Searches: how to programmatically add a Workbook_BeforePrint event macro to multiple .xlsm workbooks with Aspose.Cells C# | batch insert VBA code into macro‑enabled Excel files using Aspose.Cells .NET | prevent printing in Excel workbooks by adding a VBA macro with Aspose.Cells | create or update a VBA project in a .xlsm workbook before inserting a macro using Aspose.Cells | process a folder of .xlsm files and add a printing‑disable macro in C#
// Tags: batch add VBA macro Aspose.Cells .NET | ensure VBA project exists in .xlsm workbook | modify ThisWorkbook module programmatically | save macro-enabled workbook with SaveFormat.Xlsm | disable printing via VBA macro in Excel

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AddPrintPreventionMacro
{
    // The utility scans an input directory for .xlsm files, loads each workbook with Aspose.Cells, creates a VBA project when missing, appends a Workbook_BeforePrint macro to the ThisWorkbook module (avoiding duplicates), and saves the updated workbooks to a specified output folder.
    class Program
    {
        // Macro code that disables printing by handling the Workbook_BeforePrint event
        private const string PrintPreventionMacro = 
            "Private Sub Workbook_BeforePrint(Cancel As Boolean)\r\n" +
            "    MsgBox \"Printing is disabled.\"\r\n" +
            "    Cancel = True\r\n" +
            "End Sub";

        static void Main(string[] args)
        {
            // Determine input and output folders
            string inputFolder;
            string outputFolder;

            if (args.Length >= 2)
            {
                inputFolder = args[0];
                outputFolder = args[1];
            }
            else
            {
                Console.WriteLine("Usage: AddPrintPreventionMacro <inputFolder> <outputFolder>");
                return;
            }

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder does not exist: {inputFolder}");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Could not create output folder '{outputFolder}'. {ex.Message}");
                    return;
                }
            }

            string[] files = Directory.GetFiles(inputFolder, "*.xlsm", SearchOption.TopDirectoryOnly);
            if (files.Length == 0)
            {
                Console.WriteLine("No macro‑enabled (.xlsm) workbooks found in the input folder.");
                return;
            }

            foreach (string filePath in files)
            {
                string fileName = Path.GetFileName(filePath);
                string outputPath = Path.Combine(outputFolder, fileName);

                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Ensure a VBA project exists; if not, create one by saving and reloading
                    if (workbook.VbaProject == null)
                    {
                        string tempPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xlsm");
                        workbook.Save(tempPath, SaveFormat.Xlsm);
                        workbook = new Workbook(tempPath);
                        File.Delete(tempPath);
                    }

                    VbaProject vbaProject = workbook.VbaProject;

                    // Locate an existing Document module (ThisWorkbook) or create a new one
                    VbaModule docModule = null;
                    foreach (VbaModule module in vbaProject.Modules)
                    {
                        if (module.Type == VbaModuleType.Document)
                        {
                            docModule = module;
                            break;
                        }
                    }

                    if (docModule == null)
                    {
                        int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Document, "ThisWorkbook");
                        docModule = vbaProject.Modules[moduleIndex];
                    }

                    // Append the macro code if it is not already present
                    if (docModule.Codes == null || !docModule.Codes.Contains("Workbook_BeforePrint"))
                    {
                        // Preserve any existing code and add the new macro
                        string existingCode = docModule.Codes ?? string.Empty;
                        if (!string.IsNullOrWhiteSpace(existingCode) && !existingCode.EndsWith("\r\n"))
                        {
                            existingCode += "\r\n";
                        }
                        docModule.Codes = existingCode + PrintPreventionMacro;
                    }

                    // Save the modified workbook
                    workbook.Save(outputPath, SaveFormat.Xlsm);
                    Console.WriteLine($"Processed: {fileName} -> {outputPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process '{fileName}': {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }
    }
}
