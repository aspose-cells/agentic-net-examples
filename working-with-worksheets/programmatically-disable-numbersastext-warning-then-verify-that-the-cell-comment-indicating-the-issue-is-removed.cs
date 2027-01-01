using System;
using System.IO;
using Aspose.Cells;

namespace DisableNumbersAsTextWarning
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook with a cell that contains a number stored as text.
                // -----------------------------------------------------------------
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Put a numeric value as text (e.g., "123") into cell A1.
                ws.Cells["A1"].PutValue("123"); // stored as string, triggers NumbersAsText warning.

                // Save the initial workbook for reference.
                string originalFile = "Original.xlsx";
                wb.Save(originalFile, SaveFormat.Xlsx);
                Console.WriteLine($"Created workbook \"{originalFile}\" with a number stored as text in A1.");

                // -----------------------------------------------------------------
                // 2. Check whether Aspose.Cells added a comment for the NumbersAsText warning.
                // -----------------------------------------------------------------
                bool commentExistsBefore = FindNumbersAsTextComment(ws, out int commentIndexBefore);
                Console.WriteLine($"Comment indicating NumbersAsText warning before disabling: {(commentExistsBefore ? "FOUND" : "NOT FOUND")}");

                // -----------------------------------------------------------------
                // 3. Disable the NumbersAsText warning programmatically.
                // -----------------------------------------------------------------
                // Access the error‑check options collection of the worksheet.
                ErrorCheckOptionCollection ecc = ws.ErrorCheckOptions;

                // The collection always contains at least one default option.
                if (ecc.Count == 0)
                {
                    Console.WriteLine("No ErrorCheckOption available; cannot modify warning settings.");
                }
                else
                {
                    // Use the first existing option.
                    ErrorCheckOption option = ecc[0];

                    // Disable the specific warning type: Numbers stored as text.
                    option.SetErrorCheck(ErrorCheckType.NumberStoredAsText, false);

                    // Apply the option to the whole used range of the sheet.
                    int maxRow = ws.Cells.MaxDataRow;
                    int maxCol = ws.Cells.MaxDataColumn;
                    if (maxRow < 0) maxRow = 0;
                    if (maxCol < 0) maxCol = 0;
                    CellArea area = CellArea.CreateCellArea(0, 0, maxRow, maxCol);
                    option.AddRange(area);
                }

                // Save the workbook after disabling the warning.
                string disabledFile = "DisabledNumbersAsTextWarning.xlsx";
                wb.Save(disabledFile, SaveFormat.Xlsx);
                Console.WriteLine($"Saved workbook \"{disabledFile}\" after disabling the NumbersAsText warning.");

                // -----------------------------------------------------------------
                // 4. Verify that the comment indicating the issue has been removed.
                // -----------------------------------------------------------------
                if (File.Exists(disabledFile))
                {
                    Workbook wbReloaded = new Workbook(disabledFile);
                    Worksheet wsReloaded = wbReloaded.Worksheets[0];

                    bool commentExistsAfter = FindNumbersAsTextComment(wsReloaded, out int commentIndexAfter);
                    Console.WriteLine($"Comment indicating NumbersAsText warning after disabling: {(commentExistsAfter ? "FOUND" : "NOT FOUND")}");

                    // Final result output.
                    if (!commentExistsAfter)
                    {
                        Console.WriteLine("Verification succeeded: the NumbersAsText comment has been removed.");
                    }
                    else
                    {
                        Console.WriteLine("Verification failed: the NumbersAsText comment is still present.");
                    }
                }
                else
                {
                    Console.WriteLine($"Error: The file \"{disabledFile}\" was not found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Searches the worksheet's comment collection for a comment whose note contains the typical
        /// NumbersAsText warning text ("Number stored as text").
        /// </summary>
        /// <param name="ws">Worksheet to search.</param>
        /// <param name="foundIndex">If found, receives the comment index; otherwise -1.</param>
        /// <returns>True if such a comment exists; otherwise false.</returns>
        private static bool FindNumbersAsTextComment(Worksheet ws, out int foundIndex)
        {
            foundIndex = -1;
            CommentCollection comments = ws.Comments;
            for (int i = 0; i < comments.Count; i++)
            {
                Comment c = comments[i];
                if (!string.IsNullOrEmpty(c.Note) &&
                    c.Note.IndexOf("Number stored as text", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    foundIndex = i;
                    return true;
                }
            }
            return false;
        }
    }
}