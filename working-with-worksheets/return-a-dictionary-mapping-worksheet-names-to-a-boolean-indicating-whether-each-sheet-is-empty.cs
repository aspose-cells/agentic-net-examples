using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace WorksheetEmptyChecker
{
    class Program
    {
        /// <summary>
        /// Determines whether each worksheet in the given workbook is empty.
        /// A worksheet is considered empty when its Cells collection has no data,
        /// i.e., Cells.MaxDataRow returns -1 (or Cells.MaxDataColumn returns -1).
        /// </summary>
        /// <param name="workbookPath">Full path to the Excel file.</param>
        /// <returns>Dictionary where key = worksheet name, value = true if empty, false otherwise.</returns>
        static Dictionary<string, bool> GetWorksheetEmptyMap(string workbookPath)
        {
            var result = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);

            // Load the workbook. Any format supported by Aspose.Cells is accepted.
            Workbook workbook = new Workbook(workbookPath);

            // Iterate through all worksheets.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Cells.MaxDataRow returns -1 when there is no cell containing data.
                // Using MaxDataRow is sufficient; MaxDataColumn would give the same result.
                bool isEmpty = sheet.Cells.MaxDataRow == -1;
                result[sheet.Name] = isEmpty;
            }

            return result;
        }

        static void Main(string[] args)
        {
            try
            {
                // Expect the first argument to be the path to the Excel file.
                // If not provided, show usage and exit.
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: WorksheetEmptyChecker <path-to-workbook>");
                    return;
                }

                string workbookPath = args[0];

                if (!System.IO.File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: File not found - \"{workbookPath}\"");
                    return;
                }

                Dictionary<string, bool> emptyMap = GetWorksheetEmptyMap(workbookPath);

                Console.WriteLine("Worksheet emptiness report:");
                foreach (var kvp in emptyMap)
                {
                    Console.WriteLine($"- \"{kvp.Key}\": {(kvp.Value ? "Empty" : "Not Empty")}");
                }
            }
            catch (Exception ex)
            {
                // Any unexpected exception is reported to the console.
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}