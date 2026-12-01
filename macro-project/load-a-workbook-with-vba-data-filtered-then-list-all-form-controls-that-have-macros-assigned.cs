// Title: List Excel form controls that have macros assigned using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to list form controls with macros in an .xlsm workbook | extract VBA form control names that call event procedures with Aspose.Cells .NET | retrieve Excel controls that have assigned macros using Aspose.Cells C# API | parse VBA designer and class modules to find controls with macros in a macro‑enabled file | load a macro‑enabled workbook and enumerate form controls linked to VBA macros
// Tags: list form controls with macros Aspose.Cells | extract VBA event procedures C# | load macro-enabled workbook Aspose.Cells | parse VBA designer modules .xlsm | identify controls assigned to macros .NET

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaFormControls
{
    // The example loads a macro‑enabled Excel workbook with Aspose.Cells, accesses its VbaProject, scans Designer and Class VBA modules for event‑procedure definitions using a regular expression, gathers the names of form controls that have macros assigned, and outputs the list to the console.
    class Program
    {
        static void Main(string[] args)
        {
            const string workbookPath = "SampleWithForms.xlsm";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found -> {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook. LoadOptions without a specific filter loads the whole file,
                // which is sufficient for extracting VBA information.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                Workbook workbook = new Workbook(workbookPath, loadOptions);

                // Access the VBA project.
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Collect control names that have event procedures (macros) assigned.
                var controlsWithMacros = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                // Regex to capture control name from a typical VBA event procedure:
                // Private Sub ControlName_Event()
                Regex eventProcRegex = new Regex(
                    @"(?i)private\s+sub\s+([A-Za-z0-9_]+?)_[A-Za-z0-9_]+\s*\(",
                    RegexOptions.Compiled);

                foreach (VbaModule module in vbaProject.Modules)
                {
                    // Event procedures can be in Designer (UserForm) or Class modules.
                    if (module.Type != VbaModuleType.Designer && module.Type != VbaModuleType.Class)
                        continue;

                    string code = module.Codes;
                    if (string.IsNullOrEmpty(code))
                        continue;

                    foreach (Match match in eventProcRegex.Matches(code))
                    {
                        if (match.Groups.Count > 1)
                        {
                            string controlName = match.Groups[1].Value;
                            if (!string.IsNullOrWhiteSpace(controlName))
                                controlsWithMacros.Add(controlName);
                        }
                    }
                }

                // Output the results.
                Console.WriteLine("Form controls that have macros (event procedures) assigned:");
                if (controlsWithMacros.Count == 0)
                {
                    Console.WriteLine("  None found.");
                }
                else
                {
                    foreach (string ctrl in controlsWithMacros)
                        Console.WriteLine($"  - {ctrl}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
