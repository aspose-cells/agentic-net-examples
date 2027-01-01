// Title: Copy VBA macros from an .xlsm workbook to another workbook and resolve module name conflicts with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy VBA modules from one .xlsm file to another and rename duplicates | how to transfer a macro-enabled workbook's VBA project to a different workbook using Aspose.Cells | C# update VBA code references after copying modules with Aspose.Cells | copy UserForm designer storage between macro-enabled Excel files in .NET | resolve VBA module name clashes when merging two .xlsm workbooks with Aspose.Cells
// Tags: copy VBA modules between macro-enabled workbooks Aspose.Cells | handle VBA module name clashes in .NET | update VBA code after module rename Aspose.Cells | transfer UserForm designer storage with Aspose.Cells | save macro-enabled workbook as Xlsm using Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace MacroCopyDemo
{
    // The example validates source and destination paths, loads both workbooks, copies each VBA module (including UserForm designer storage) into the destination VbaProject, renames modules when a name conflict occurs, updates all code references to the new module names, and saves the result as a macro‑enabled .xlsm file.
    class Program
    {
        /// <param name="sourcePath">Full path to the source macro‑enabled workbook (e.g., .xlsm).</param>
        /// <param name="destinationPath">Full path to the destination workbook (can be .xlsx or .xlsm).</param>
        /// <param name="outputPath">Full path where the resulting workbook will be saved (must be .xlsm).</param>
        public static void CopyMacroAndUpdateReferences(string sourcePath, string destinationPath, string outputPath)
        {
            if (!File.Exists(sourcePath))
                throw new FileNotFoundException($"Source workbook not found: {sourcePath}");

            if (!File.Exists(destinationPath))
                throw new FileNotFoundException($"Destination workbook not found: {destinationPath}");

            // Load workbooks
            Workbook srcWb = new Workbook(sourcePath);
            Workbook destWb = new Workbook(destinationPath);

            // Ensure both workbooks have a VBA project (Aspose creates an empty one if none exists)
            VbaProject srcVba = srcWb.VbaProject;
            VbaProject destVba = destWb.VbaProject;

            // Mapping of original module names to the names used in the destination (after possible rename)
            Dictionary<string, string> renameMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            // First pass: copy modules and collect rename information
            foreach (VbaModule srcModule in srcVba.Modules)
            {
                string originalName = srcModule.Name;
                string targetName = originalName;

                // Check for name clash in destination
                bool nameExists = destVba.Modules.Any(m => string.Equals(m.Name, targetName, StringComparison.OrdinalIgnoreCase));
                if (nameExists)
                {
                    targetName = originalName + "_Copy";
                }

                // Record rename (even if unchanged, for uniform processing later)
                renameMap[originalName] = targetName;

                // Add module to destination
                int newIndex = destVba.Modules.Add(srcModule.Type, targetName);
                VbaModule destModule = destVba.Modules[newIndex];
                destModule.Codes = srcModule.Codes;

                // If the module is a UserForm (Designer), copy its designer storage as well
                if (srcModule.Type == VbaModuleType.Designer)
                {
                    byte[] designerData = srcVba.Modules.GetDesignerStorage(originalName);
                    if (designerData != null && designerData.Length > 0)
                    {
                        destVba.Modules.AddDesignerStorage(targetName, designerData);
                    }
                }
            }

            // Second pass: update references inside VBA code where modules were renamed
            foreach (VbaModule destModule in destVba.Modules)
            {
                string updatedCode = destModule.Codes;

                foreach (var kvp in renameMap)
                {
                    string oldName = kvp.Key;
                    string newName = kvp.Value;

                    // Skip if names are identical (no rename needed)
                    if (string.Equals(oldName, newName, StringComparison.OrdinalIgnoreCase))
                        continue;

                    // Simple textual replacement – works for most cases (e.g., Sub calls, variable types)
                    // Use word boundaries to avoid partial replacements
                    // Since VBA is not case‑sensitive, we replace in a case‑insensitive manner
                    updatedCode = ReplaceWholeWord(updatedCode, oldName, newName);
                }

                destModule.Codes = updatedCode;
            }

            // Save the resulting workbook as a macro‑enabled file
            destWb.Save(outputPath, SaveFormat.Xlsm);
            Console.WriteLine($"Macro copied successfully. Output saved to: {outputPath}");
        }

        /// <summary>
        /// Replaces whole word occurrences of a pattern in a source string, ignoring case.
        /// </summary>
        private static string ReplaceWholeWord(string source, string word, string replacement)
        {
            // Use simple scanning to avoid pulling in Regex (which would add extra overhead)
            // This implementation treats letters, digits and underscore as word characters.
            if (string.IsNullOrEmpty(source) || string.IsNullOrEmpty(word))
                return source;

            int index = 0;
            while ((index = source.IndexOf(word, index, StringComparison.OrdinalIgnoreCase)) != -1)
            {
                bool isStartBoundary = index == 0 || !IsWordChar(source[index - 1]);
                int endPos = index + word.Length;
                bool isEndBoundary = endPos == source.Length || !IsWordChar(source[endPos]);

                if (isStartBoundary && isEndBoundary)
                {
                    source = source.Substring(0, index) + replacement + source.Substring(endPos);
                    index += replacement.Length;
                }
                else
                {
                    index = endPos;
                }
            }

            return source;
        }

        private static bool IsWordChar(char ch)
        {
            return char.IsLetterOrDigit(ch) || ch == '_';
        }

        static void Main(string[] args)
        {
            // Example usage – adjust paths as needed.
            string sourceWorkbook = "SourceMacroWorkbook.xlsm";
            string destinationWorkbook = "DestinationWorkbook.xlsm";
            string resultWorkbook = "ResultWorkbook.xlsm";

            try
            {
                CopyMacroAndUpdateReferences(sourceWorkbook, destinationWorkbook, resultWorkbook);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during macro copy: " + ex.Message);
            }
        }
    }
}
