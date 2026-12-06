// Title: Create an XLSX workbook in C#, merge cells R2:S2 and set the merged range to read‑only using Aspose.Cells
// Common Searches: C# Aspose.Cells merge cells R2:S2 and lock the merged range | How to set read‑only protection on a specific merged area in Excel with Aspose.Cells | Aspose.Cells protect worksheet without password after merging cells | Unlock all cells then lock only a merged region using Aspose.Cells in .NET | Save a workbook with protected merged cells as XLSX using Aspose.Cells C#
// Tags: merge cells R2:S2 Aspose.Cells | lock merged range read‑only Aspose.Cells | apply unlocked style to all cells Aspose.Cells | protect worksheet without password Aspose.Cells | save as Xlsx using Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsMergeProtectDemo
{
    // The example creates a new workbook, merges cells R2:S2 on the first worksheet, inserts a value, unlocks all cells, locks only the merged region, protects the worksheet without a password, and saves the file as MergedProtected.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // 2. Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // 3. Create the range R2:S2 and merge it
                Aspose.Cells.Range mergedRange = sheet.Cells.CreateRange("R2", "S2");
                mergedRange.Merge();

                // 4. Put a sample value into the merged region (upper‑left cell)
                sheet.Cells["R2"].PutValue("Read‑Only Merged Cell");

                // 5. Unlock all cells first (ensures only the merged region stays locked)
                Style unlockedStyle = workbook.CreateStyle();
                unlockedStyle.IsLocked = false;
                sheet.Cells.ApplyStyle(unlockedStyle, new StyleFlag { All = true });

                // 6. Lock the merged region (read‑only)
                Style lockedStyle = workbook.CreateStyle();
                lockedStyle.IsLocked = true;
                mergedRange.ApplyStyle(lockedStyle, new StyleFlag { All = true });

                // 7. Protect the worksheet (no password needed for read‑only protection)
                sheet.Protect(ProtectionType.All);

                // 8. Save the workbook as XLSX
                string outputPath = "MergedProtected.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook created, merged cells protected, and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
