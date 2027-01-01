// Title: How to use a custom LoadFilter in Aspose.Cells for .NET to skip hidden worksheets when loading an XLSX file
// Common Searches: Aspose.Cells C# load workbook without hidden sheets using LoadFilter | skip invisible worksheets when opening Excel file with Aspose.Cells .NET | custom LoadFilter implementation to ignore hidden worksheets in Aspose.Cells | load only visible worksheets from XLSX using Aspose.Cells LoadOptions | remove very hidden worksheets programmatically with Aspose.Cells C#
// Tags: Aspose.Cells custom LoadFilter implementation | load workbook with hidden sheet filter | skip invisible worksheets during XLSX load | filter hidden worksheets using LoadOptions | remove very hidden sheets programmatically

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace SkipInvisibleSheetsDemo
{
    // Custom LoadFilter that skips worksheets whose names are marked as hidden.
    // The example creates a SkipInvisibleSheetsLoadFilter that overrides StartSheet to reject worksheets whose names are identified as hidden. It first loads the workbook lightly to collect hidden sheet names, builds the filter, assigns it to LoadOptions, and reloads the workbook applying the filter. Any remaining hidden sheets are removed after loading, and the resulting workbook is saved to a new XLSX file.
    public class SkipInvisibleSheetsLoadFilter : LoadFilter
    {
        private readonly HashSet<string> _hiddenSheetNames;

        public SkipInvisibleSheetsLoadFilter(IEnumerable<string> hiddenSheetNames)
        {
            _hiddenSheetNames = new HashSet<string>(hiddenSheetNames, StringComparer.OrdinalIgnoreCase);
        }

        // Called for each worksheet during loading.
        // Return false to skip loading the worksheet.
        // Using 'new' because the base methods are not virtual in the referenced version.
        public new bool StartSheet(string sheetName)
        {
            if (_hiddenSheetNames.Contains(sheetName))
            {
                Console.WriteLine($"Skipping hidden worksheet \"{sheetName}\".");
                return false;
            }

            return true;
        }

        // Required method – keep default behavior for rows.
        public new bool StartRow(int row)
        {
            return true;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "output.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // -------------------------------------------------------------
                // Step 1: Load the workbook once (without any filter) to discover
                // which worksheets are hidden. This temporary load is lightweight
                // because we only need the worksheet visibility information.
                // -------------------------------------------------------------
                Workbook tempWorkbook = new Workbook(inputFile);
                List<string> hiddenSheetNames = new List<string>();

                for (int i = 0; i < tempWorkbook.Worksheets.Count; i++)
                {
                    Worksheet ws = tempWorkbook.Worksheets[i];
                    if (!ws.IsVisible) // Hidden or VeryHidden
                    {
                        hiddenSheetNames.Add(ws.Name);
                        Console.WriteLine($"Worksheet \"{ws.Name}\" (index {i}) is hidden.");
                    }
                }

                // -------------------------------------------------------------
                // Step 2: Create a custom LoadFilter that will skip the hidden sheets.
                // -------------------------------------------------------------
                SkipInvisibleSheetsLoadFilter filter = new SkipInvisibleSheetsLoadFilter(hiddenSheetNames);

                // -------------------------------------------------------------
                // Step 3: Configure LoadOptions to use the custom filter.
                // -------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    LoadFilter = filter
                };

                // -------------------------------------------------------------
                // Step 4: Load the workbook again, this time applying the filter.
                // -------------------------------------------------------------
                Workbook filteredWorkbook = new Workbook(inputFile, loadOptions);

                // In case the filter does not skip hidden sheets (due to API version differences),
                // remove any hidden worksheets after loading as a safety net.
                for (int i = filteredWorkbook.Worksheets.Count - 1; i >= 0; i--)
                {
                    Worksheet ws = filteredWorkbook.Worksheets[i];
                    if (!ws.IsVisible)
                    {
                        filteredWorkbook.Worksheets.RemoveAt(i);
                        Console.WriteLine($"Removed hidden worksheet \"{ws.Name}\" after load.");
                    }
                }

                // -------------------------------------------------------------
                // Step 5: Save the resulting workbook.
                // -------------------------------------------------------------
                filteredWorkbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputFile}\".");
                Console.WriteLine($"Total worksheets after filtering: {filteredWorkbook.Worksheets.Count}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
