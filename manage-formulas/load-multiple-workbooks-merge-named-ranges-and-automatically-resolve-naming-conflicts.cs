using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using Aspose.Cells;

namespace MergeNamedRanges
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// Usage: MergeNamedRanges.exe output.xlsx input1.xlsx input2.xlsx [input3.xlsx ...]
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: MergeNamedRanges.exe <output.xlsx> <input1.xlsx> [<input2.xlsx> ...]");
                return;
            }

            string outputPath = args[0];
            string[] inputFiles = args.Skip(1).ToArray();

            // Validate input files
            foreach (var file in inputFiles)
            {
                if (!File.Exists(file))
                {
                    Console.WriteLine($"Error: Input file not found - {file}");
                    return;
                }
            }

            try
            {
                // Create an empty workbook that will hold the merged result
                Workbook targetWorkbook = new Workbook();

                // Keep a map of original sheet names to the names they receive in the target workbook
                Dictionary<string, string> sheetNameMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                // Process each source workbook
                foreach (var inputFile in inputFiles)
                {
                    Console.WriteLine($"Loading workbook: {inputFile}");
                    Workbook sourceWorkbook;
                    try
                    {
                        sourceWorkbook = new Workbook(inputFile);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to load workbook '{inputFile}': {ex.Message}");
                        continue;
                    }

                    // 1. Copy worksheets and build sheet name map
                    foreach (Worksheet srcWs in sourceWorkbook.Worksheets)
                    {
                        int newIndex = targetWorkbook.Worksheets.AddCopy(srcWs.Name);
                        Worksheet tgtWs = targetWorkbook.Worksheets[newIndex];
                        sheetNameMap[srcWs.Name] = tgtWs.Name;
                        Console.WriteLine($"  Copied sheet '{srcWs.Name}' as '{tgtWs.Name}'");
                    }

                    // 2. Merge global named ranges (Workbook-level) if the API is available
                    NameCollection targetGlobalNames = GetWorkbookNames(targetWorkbook);
                    NameCollection sourceGlobalNames = GetWorkbookNames(sourceWorkbook);
                    if (sourceGlobalNames != null && targetGlobalNames != null)
                    {
                        MergeNameCollection(sourceGlobalNames, targetGlobalNames, sheetNameMap, isWorksheetLevel: false);
                    }

                    // 3. Merge worksheet‑level named ranges
                    foreach (Worksheet srcWs in sourceWorkbook.Worksheets)
                    {
                        if (!sheetNameMap.TryGetValue(srcWs.Name, out string tgtWsName))
                            continue; // should not happen

                        Worksheet tgtWs = targetWorkbook.Worksheets[tgtWsName];

                        // Use reflection to access Worksheet.Names (may not exist in older versions)
                        var srcNamesProp = srcWs.GetType().GetProperty("Names");
                        var tgtNamesProp = tgtWs.GetType().GetProperty("Names");

                        if (srcNamesProp != null && tgtNamesProp != null)
                        {
                            var srcNames = srcNamesProp.GetValue(srcWs) as NameCollection;
                            var tgtNames = tgtNamesProp.GetValue(tgtWs) as NameCollection;

                            if (srcNames != null && tgtNames != null)
                            {
                                MergeNameCollection(srcNames, tgtNames, sheetNameMap, isWorksheetLevel: true);
                            }
                        }
                    }
                }

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the merged workbook
                Console.WriteLine($"Saving merged workbook to: {outputPath}");
                targetWorkbook.Save(outputPath);
                Console.WriteLine("Merge completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Retrieves the workbook‑level NameCollection via reflection (handles versions where the property may be missing).
        /// </summary>
        private static NameCollection GetWorkbookNames(Workbook wb)
        {
            var prop = wb.GetType().GetProperty("Names");
            return prop?.GetValue(wb) as NameCollection;
        }

        /// <summary>
        /// Merges a collection of named ranges into a target collection, resolving name conflicts.
        /// </summary>
        /// <param name="sourceNames">Source NameCollection.</param>
        /// <param name="targetNames">Target NameCollection.</param>
        /// <param name="sheetMap">Mapping of source sheet names to target sheet names.</param>
        /// <param name="isWorksheetLevel">True if the collection belongs to a worksheet.</param>
        private static void MergeNameCollection(
            NameCollection sourceNames,
            NameCollection targetNames,
            Dictionary<string, string> sheetMap,
            bool isWorksheetLevel)
        {
            foreach (object obj in sourceNames)
            {
                // Use reflection to read properties of the Name object
                var nameObj = obj;
                var nameProp = nameObj.GetType().GetProperty("Name");
                var refersToProp = nameObj.GetType().GetProperty("RefersTo");
                var isVisibleProp = nameObj.GetType().GetProperty("IsVisible");

                string srcName = nameProp?.GetValue(nameObj) as string ?? string.Empty;
                string refersTo = refersToProp?.GetValue(nameObj) as string ?? string.Empty;

                // Update sheet references in the RefersTo string
                string updatedRefersTo = refersTo;
                foreach (var kvp in sheetMap)
                {
                    updatedRefersTo = updatedRefersTo.Replace($"{kvp.Key}!", $"{kvp.Value}!");
                }

                // Determine a unique name in the target collection
                string uniqueName = GetUniqueName(targetNames, srcName);

                // Add the name to the target collection (handle overload differences via reflection)
                MethodInfo addMethod = targetNames.GetType().GetMethod("Add", new[] { typeof(string), typeof(string) });
                object added = null;
                if (addMethod != null)
                {
                    added = addMethod.Invoke(targetNames, new object[] { uniqueName, updatedRefersTo });
                }
                else
                {
                    // Fallback to three‑parameter overload (name, refersTo, isVisible)
                    addMethod = targetNames.GetType().GetMethod("Add", new[] { typeof(string), typeof(string), typeof(bool) });
                    if (addMethod != null)
                    {
                        added = addMethod.Invoke(targetNames, new object[] { uniqueName, updatedRefersTo, true });
                    }
                }

                // Preserve visibility if possible
                if (added != null && isVisibleProp != null && isVisibleProp.CanWrite)
                {
                    bool isVisible = (bool)(isVisibleProp.GetValue(nameObj) ?? true);
                    var targetIsVisibleProp = added.GetType().GetProperty("IsVisible");
                    if (targetIsVisibleProp != null && targetIsVisibleProp.CanWrite)
                    {
                        targetIsVisibleProp.SetValue(added, isVisible);
                    }
                }

                string scope = isWorksheetLevel ? "worksheet‑level" : "global";
                Console.WriteLine($"  Added {scope} name '{uniqueName}' -> {updatedRefersTo}");
            }
        }

        /// <summary>
        /// Generates a unique name that does not exist in the provided NameCollection.
        /// </summary>
        /// <param name="collection">Existing NameCollection.</param>
        /// <param name="baseName">Proposed name.</param>
        /// <returns>Unique name.</returns>
        private static string GetUniqueName(NameCollection collection, string baseName)
        {
            HashSet<string> existing = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (object obj in collection)
            {
                var nameProp = obj.GetType().GetProperty("Name");
                string name = nameProp?.GetValue(obj) as string;
                if (!string.IsNullOrEmpty(name))
                {
                    existing.Add(name);
                }
            }

            if (!existing.Contains(baseName))
                return baseName;

            int suffix = 1;
            string candidate;
            do
            {
                candidate = $"{baseName}_{suffix}";
                suffix++;
            } while (existing.Contains(candidate));

            return candidate;
        }
    }
}