// Title: Copy a VBA macro (module or UserForm) from one .xlsm workbook to another and rename its controls using Aspose.Cells for .NET
// Common Searches: how to copy a VBA module from a source .xlsm file to a destination workbook using Aspose.Cells C# | replace control names in a copied UserForm VBA code with Aspose.Cells .NET | preserve UserForm designer storage when duplicating a macro-enabled Excel workbook in C# | Aspose.Cells copy VBA macro and update control references programmatically | C# method to copy VBA project between macro-enabled workbooks and rename controls
// Tags: VbaProject module copy Aspose.Cells C# | rename VBA control references Aspose.Cells | retain UserForm designer storage Aspose.Cells | duplicate macro-enabled .xlsm workbook Aspose.Cells | copy VBA macro between workbooks C#

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsMacroCopy
{
    // Demonstrates a C# method that loads a source .xlsm workbook, extracts a specified VBA module or UserForm, adds an identical module to a destination workbook, copies the VBA code (including designer storage for UserForms), replaces old control names with new ones via a dictionary, and saves the result as a macro‑enabled file using Aspose.Cells.
    class Program
    {
        /// <param name="sourcePath">Full path to the source workbook (must be macro‑enabled, e.g., .xlsm).</param>
        /// <param name="destPath">Full path to the destination workbook (will be overwritten).</param>
        /// <param name="macroName">Name of the VBA module/userform to copy.</param>
        /// <param name="controlNameMap">
        /// Dictionary where key = old control name, value = new control name.
        /// The method will replace occurrences of the old name with the new name in the VBA code.
        /// </param>
        static void CopyMacroAndUpdateControls(string sourcePath, string destPath, string macroName, Dictionary<string, string> controlNameMap)
        {
            if (!File.Exists(sourcePath))
                throw new FileNotFoundException($"Source workbook not found: {sourcePath}");

            // Load source workbook (must preserve VBA)
            Workbook srcWorkbook = new Workbook(sourcePath);
            VbaProject srcVba = srcWorkbook.VbaProject;

            // Load (or create) destination workbook
            Workbook destWorkbook;
            if (File.Exists(destPath))
                destWorkbook = new Workbook(destPath);
            else
                destWorkbook = new Workbook(); // creates a blank workbook

            VbaProject destVba = destWorkbook.VbaProject;

            // Find the source module by name
            VbaModule srcModule = null;
            foreach (VbaModule mod in srcVba.Modules)
            {
                if (string.Equals(mod.Name, macroName, StringComparison.OrdinalIgnoreCase))
                {
                    srcModule = mod;
                    break;
                }
            }

            if (srcModule == null)
                throw new ArgumentException($"Macro/module named '{macroName}' was not found in the source workbook.");

            // Add a module of the same type and name to the destination project
            int destIndex = destVba.Modules.Add(srcModule.Type, srcModule.Name);
            VbaModule destModule = destVba.Modules[destIndex];

            // Copy the VBA source code
            destModule.Codes = srcModule.Codes;

            // If the module is a Designer (UserForm), also copy its designer storage (binary .frx data)
            if (srcModule.Type == VbaModuleType.Designer)
            {
                byte[] designerData = srcVba.Modules.GetDesignerStorage(srcModule.Name);
                if (designerData != null && designerData.Length > 0)
                {
                    // Ensure any existing storage with the same name is removed first
                    // (Aspose.Cells does not provide a direct remove, so we simply overwrite)
                    destVba.Modules.AddDesignerStorage(srcModule.Name, designerData);
                }
            }

            // Update control references inside the VBA code
            if (controlNameMap != null && controlNameMap.Count > 0)
            {
                string updatedCode = destModule.Codes;
                foreach (var kvp in controlNameMap)
                {
                    // Simple string replace – works for most cases where control names appear as literals
                    // e.g., Me.CommandButton1 -> Me.NewButtonName
                    updatedCode = updatedCode.Replace(kvp.Key, kvp.Value);
                }
                destModule.Codes = updatedCode;
            }

            // Save the destination workbook as a macro‑enabled file
            destWorkbook.Save(destPath, SaveFormat.Xlsm);
            Console.WriteLine($"Macro '{macroName}' successfully copied to '{destPath}'.");
        }

        static void Main(string[] args)
        {
            // Example usage:
            //   source.xlsm  -> contains a UserForm named "MyForm" with a button "cmdOk"
            //   dest.xlsm    -> target workbook (will be created/overwritten)
            //   We want to rename "cmdOk" to "cmdConfirm" inside the copied form.

            string sourceFile = "source.xlsm";
            string destinationFile = "dest.xlsm";
            string macroToCopy = "MyForm"; // name of the UserForm or standard module

            // Map old control names to new ones
            var controlMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "cmdOk", "cmdConfirm" },
                { "txtInput", "txtUserInput" } // add more mappings as needed
            };

            try
            {
                CopyMacroAndUpdateControls(sourceFile, destinationFile, macroToCopy, controlMap);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }
    }
}
