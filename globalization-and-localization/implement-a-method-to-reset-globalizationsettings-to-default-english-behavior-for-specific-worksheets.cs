using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsGlobalizationReset
{
    class Program
    {
        /// <summary>
        /// Resets the display of boolean and error values in the given worksheet to the default English
        /// representation by converting those cells to string literals ("TRUE"/"FALSE" and the error text).
        /// This makes the worksheet independent of any custom GlobalizationSettings applied to the workbook.
        /// </summary>
        /// <param name="ws">The worksheet to process.</param>
        static void ResetWorksheetGlobalizationToEnglish(Worksheet ws)
        {
            if (ws == null) throw new ArgumentNullException(nameof(ws));

            Cells cells = ws.Cells;

            // MaxDisplayRange returns a Range that defines the used range of the worksheet.
            Aspose.Cells.Range usedRange = cells.MaxDisplayRange;

            int startRow = usedRange.FirstRow;
            int endRow = usedRange.FirstRow + usedRange.RowCount - 1;
            int startCol = usedRange.FirstColumn;
            int endCol = usedRange.FirstColumn + usedRange.ColumnCount - 1;

            for (int row = startRow; row <= endRow; row++)
            {
                for (int col = startCol; col <= endCol; col++)
                {
                    Cell cell = cells[row, col];
                    if (cell == null) continue;

                    switch (cell.Type)
                    {
                        case CellValueType.IsBool:
                            // Convert boolean to its English string representation.
                            cell.PutValue(cell.BoolValue ? "TRUE" : "FALSE");
                            break;

                        case CellValueType.IsError:
                            // Store the error token as a plain string.
                            string err = cell.StringValue; // e.g., "#DIV/0!"
                            cell.PutValue(err);
                            break;

                        default:
                            // Other cell types are left unchanged.
                            break;
                    }
                }
            }
        }

        /// <summary>
        /// Resets the globalization of the specified worksheets (by index) to default English behavior.
        /// </summary>
        /// <param name="workbook">The workbook containing the worksheets.</param>
        /// <param name="worksheetIndices">Zero‑based indices of worksheets to reset.</param>
        static void ResetWorksheetsToDefaultEnglish(Workbook workbook, IEnumerable<int> worksheetIndices)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (worksheetIndices == null) throw new ArgumentNullException(nameof(worksheetIndices));

            // Process indices in descending order to avoid shifting when removing/inserting.
            List<int> indices = new List<int>(worksheetIndices);
            indices.Sort((a, b) => b.CompareTo(a));

            foreach (int idx in indices)
            {
                if (idx < 0 || idx >= workbook.Worksheets.Count)
                {
                    Console.WriteLine($"Warning: Worksheet index {idx} is out of range. Skipping.");
                    continue;
                }

                Worksheet ws = workbook.Worksheets[idx];
                ResetWorksheetGlobalizationToEnglish(ws);
                Console.WriteLine($"Worksheet \"{ws.Name}\" (index {idx}) reset to default English representation.");
            }
        }

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and apply a custom (non‑English) globalization.
                // -----------------------------------------------------------------
                Workbook wb = new Workbook();
                Worksheet ws1 = wb.Worksheets[0];
                ws1.Name = "Data";

                // Populate some cells with boolean and error values.
                ws1.Cells["A1"].PutValue(true);    // Boolean true
                ws1.Cells["A2"].PutValue(false);   // Boolean false
                ws1.Cells["B1"].PutValue("#DIV/0!"); // Error value (as string)
                ws1.Cells["B2"].PutValue("#N/A");    // Another error

                // Apply a custom Russian globalization (example from the reference).
                wb.Settings.GlobalizationSettings = new CustomRussianGlobalizationSettings();

                Console.WriteLine("=== Before resetting (custom Russian globalization) ===");
                PrintWorksheetValues(ws1);

                // -----------------------------------------------------------------
                // 2. Reset only the first worksheet to default English behavior.
                // -----------------------------------------------------------------
                ResetWorksheetsToDefaultEnglish(wb, new[] { 0 });

                // The workbook still holds the custom globalization, but the processed
                // worksheet now contains English literals, making it appear unchanged
                // after we revert the workbook settings.
                Console.WriteLine("\n=== After resetting worksheet 0 to English ===");
                PrintWorksheetValues(ws1);

                // -----------------------------------------------------------------
                // 3. Save the workbook for visual inspection (optional).
                // -----------------------------------------------------------------
                string outputPath = "GlobalizationResetDemo.xlsx";

                // Ensure the directory exists before saving.
                string directory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                wb.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Helper method to display the string values of the first few cells of a worksheet.
        /// </summary>
        static void PrintWorksheetValues(Worksheet ws)
        {
            Cells cells = ws.Cells;
            for (int row = 0; row <= 1; row++)
            {
                for (int col = 0; col <= 1; col++)
                {
                    Cell cell = cells[row, col];
                    Console.Write($"R{row + 1}C{col + 1}: \"{cell.StringValue}\"   ");
                }
                Console.WriteLine();
            }
        }

        // -----------------------------------------------------------------
        // Custom globalization class used for demonstration.
        // -----------------------------------------------------------------
        class CustomRussianGlobalizationSettings : GlobalizationSettings
        {
            public override string GetBooleanValueString(bool bv)
            {
                return bv ? "ИСТИНА" : "ЛОЖЬ";
            }

            public override string GetErrorValueString(string err)
            {
                return err switch
                {
                    "#NAME?" => "#ИМЯ?",
                    "#DIV/0!" => "#ДЕЛ/0!",
                    "#REF!" => "#ССЫЛКА!",
                    "#VALUE!" => "#ЗНАЧ!",
                    "#N/A" => "#Н/Д",
                    "#NUM!" => "#ЧИСЛО!",
                    "#NULL!" => "#ПУСТО!",
                    _ => base.GetErrorValueString(err)
                };
            }
        }
    }
}