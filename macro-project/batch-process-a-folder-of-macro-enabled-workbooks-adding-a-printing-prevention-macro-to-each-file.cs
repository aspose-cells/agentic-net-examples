// Title: Add a no‑print VBA macro to every .xlsm workbook in a folder using Aspose.Cells for .NET (C#)
// Common Searches: C# code to insert a Workbook_BeforePrint macro into all .xlsm files in a directory with Aspose.Cells | How to batch add a printing‑disabled VBA macro to macro‑enabled Excel workbooks using Aspose.Cells | Automate adding a no‑print VBA event to multiple .xlsm files in C# | Aspose.Cells programmatically prevent printing in Excel macro‑enabled files | Process a folder of .xlsm workbooks and embed a printing‑prevention macro in C#
// Tags: batch add VBA macro Aspose.Cells C# | prevent printing Workbook_BeforePrint Aspose.Cells | process .xlsm files folder Aspose.Cells | insert VBA event into ThisWorkbook module | overwrite macro‑enabled workbook Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The C# program scans a specified directory for .xlsm files, loads each workbook with Aspose.Cells, ensures a VBA project and a ThisWorkbook module exist, prepends a Workbook_BeforePrint macro that cancels printing (avoiding duplicates), and saves the workbook back in Xlsm format, overwriting the original files.
class Program
{
    // VBA code that prevents printing. It will be placed in the workbook's ThisWorkbook module.
    private const string PrintPreventionMacro = 
@"Private Sub Workbook_BeforePrint(Cancel As Boolean)
    MsgBox ""Printing is disabled by policy.""
    Cancel = True
End Sub";

    static void Main(string[] args)
    {
        // Determine the folder to process.
        string folderPath;
        if (args.Length > 0)
        {
            folderPath = args[0];
        }
        else
        {
            Console.Write("Enter the full path of the folder containing .xlsm files: ");
            folderPath = Console.ReadLine()?.Trim('"');
        }

        if (string.IsNullOrWhiteSpace(folderPath) || !Directory.Exists(folderPath))
        {
            Console.WriteLine("Invalid folder path. Exiting.");
            return;
        }

        // Process each .xlsm file in the folder (non‑recursive).
        string[] files = Directory.GetFiles(folderPath, "*.xlsm", SearchOption.TopDirectoryOnly);
        if (files.Length == 0)
        {
            Console.WriteLine("No .xlsm files found in the specified folder.");
            return;
        }

        Console.WriteLine($"Found {files.Length} .xlsm file(s). Starting processing...");

        foreach (string filePath in files)
        {
            try
            {
                Console.WriteLine($"Processing: {Path.GetFileName(filePath)}");

                // Load the workbook.
                Workbook workbook = new Workbook(filePath);

                // Ensure the workbook has a VBA project. For .xlsm files this should be true.
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("  No VBA project found. Skipping file.");
                    continue;
                }

                // Locate the Document module (ThisWorkbook). If it does not exist, create it.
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
                    int docIndex = vbaProject.Modules.Add(VbaModuleType.Document, "ThisWorkbook");
                    docModule = vbaProject.Modules[docIndex];
                }

                // Check whether the macro already exists to avoid duplication.
                if (docModule.Codes != null && docModule.Codes.Contains("Workbook_BeforePrint"))
                {
                    Console.WriteLine("  Printing‑prevention macro already present. Skipping insertion.");
                }
                else
                {
                    // Prepend the macro to any existing code (or set it if empty).
                    string existingCode = docModule.Codes ?? string.Empty;
                    string newCode = PrintPreventionMacro + "\r\n\r\n" + existingCode;
                    docModule.Codes = newCode;
                    Console.WriteLine("  Macro inserted.");
                }

                // Save the workbook, overwriting the original file.
                workbook.Save(filePath, SaveFormat.Xlsm);
                Console.WriteLine("  Saved successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  Error processing file: {ex.Message}");
            }
        }

        Console.WriteLine("Batch processing completed.");
    }
}
