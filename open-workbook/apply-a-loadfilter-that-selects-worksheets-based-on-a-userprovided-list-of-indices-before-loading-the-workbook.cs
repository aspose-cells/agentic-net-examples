using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace LoadFilterDemo
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects two arguments:
        /// 1. Path to the source Excel file.
        /// 2. Comma‑separated list of zero‑based worksheet indices to load (e.g. "0,2,4").
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: LoadFilterDemo <sourceFilePath> <sheetIndices>");
                Console.WriteLine("Example: LoadFilterDemo \"C:\\Data\\Sample.xlsx\" \"0,2,4\"");
                return;
            }

            string sourcePath = args[0];
            string indicesArg = args[1];

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: File not found – {sourcePath}");
                return;
            }

            // Parse the list of indices
            int[] sheetIndices;
            try
            {
                sheetIndices = indicesArg
                    .Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                    .Select(s => int.Parse(s.Trim()))
                    .ToArray();

                if (sheetIndices.Length == 0)
                {
                    Console.WriteLine("Error: No sheet indices were provided.");
                    return;
                }

                if (sheetIndices.Any(i => i < 0))
                {
                    Console.WriteLine("Error: Sheet indices must be zero‑based non‑negative integers.");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error parsing sheet indices: {ex.Message}");
                return;
            }

            // Configure LoadOptions with a LoadFilter that selects the requested sheets.
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
            LoadFilter filter = null;

            try
            {
                // Try to use the SheetIndexes property (available in newer versions)
                filter = new LoadFilter();
                var prop = filter.GetType().GetProperty("SheetIndexes");
                if (prop != null && prop.CanWrite)
                {
                    prop.SetValue(filter, sheetIndices);
                    Console.WriteLine("LoadFilter configured using SheetIndexes property.");
                }
                else
                {
                    // Fallback to start sheet / sheet count constructor (contiguous range)
                    int start = sheetIndices.Min();
                    int count = sheetIndices.Max() - start + 1;
                    var ctor = typeof(LoadFilter).GetConstructor(new[] { typeof(int), typeof(int) });
                    if (ctor != null)
                    {
                        filter = (LoadFilter)ctor.Invoke(new object[] { start, count });
                        Console.WriteLine("LoadFilter configured using start sheet / sheet count constructor (contiguous range fallback).");
                    }
                    else
                    {
                        // As a last resort, use default filter (loads all sheets)
                        filter = new LoadFilter();
                        Console.WriteLine("LoadFilter could not be configured for specific sheets; loading all worksheets.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error configuring LoadFilter: {ex.Message}");
                filter = new LoadFilter(); // fallback to default
            }

            loadOptions.LoadFilter = filter;

            // Load the workbook with the configured filter
            Workbook workbook;
            try
            {
                workbook = new Workbook(sourcePath, loadOptions);
                Console.WriteLine($"Workbook loaded successfully from \"{sourcePath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // List the worksheets that were actually loaded
            Console.WriteLine("Worksheets loaded:");
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Worksheet ws = workbook.Worksheets[i];
                Console.WriteLine($"  Index {i}: \"{ws.Name}\"");
            }

            // Save the filtered workbook
            string outputPath = Path.Combine(
                Path.GetDirectoryName(sourcePath) ?? Environment.CurrentDirectory,
                $"Filtered_{Path.GetFileNameWithoutExtension(sourcePath)}.xlsx");

            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Filtered workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving filtered workbook: {ex.Message}");
            }
        }
    }
}