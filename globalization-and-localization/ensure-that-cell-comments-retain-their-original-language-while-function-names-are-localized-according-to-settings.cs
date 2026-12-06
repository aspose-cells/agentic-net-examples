// Title: Keep cell comment language unchanged while localizing Excel function names using Aspose.Cells for .NET
// Common Searches: how to retain Japanese comment text in an Excel file when using Aspose.Cells SettableGlobalizationSettings | mapping SUM to SOMME with Aspose.Cells C# without affecting cell comments | preserve cell comment author language after applying custom globalization settings in Aspose.Cells | use localized function names in formulas while keeping comment notes unchanged in .NET | reload workbook with Aspose.Cells and verify comment language is unchanged after formula localization
// Tags: Aspose.Cells SettableGlobalizationSettings function localization | preserve cell comment language Aspose.Cells | localize Excel SUM function to SOMME C# | verify comment author after workbook reload Aspose.Cells | apply custom globalization settings to workbook

using System;
using Aspose.Cells;

namespace AsposeCellsCommentLocalizationDemo
{
    // The example creates a workbook, adds a Japanese‑language comment to cell B1, configures SettableGlobalizationSettings to map the English function name "SUM" to the French "SOMME", inserts the localized formula in B2, calculates and saves the file, then reloads it to confirm that the comment's author and note remain unchanged while the localized formula still evaluates correctly.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output file
            const string outputPath = "CommentLocalizationDemo.xlsx";

            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // 2. Populate some numeric data in column A (A1:A5)
            for (int i = 0; i < 5; i++)
            {
                cells[i, 0].PutValue(i + 1); // A1=1, A2=2, ...
            }

            // 3. Add a comment in cell B1 with text in a non‑English language (Japanese example)
            int commentIndex = worksheet.Comments.Add("B1");
            Comment comment = worksheet.Comments[commentIndex];
            comment.Author = "開発者";               // Author name in Japanese
            comment.Note = "合計は列Aの合計です。"; // "The total is the sum of column A."

            // 4. Create custom globalization settings to localize the function name "SUM"
            SettableGlobalizationSettings globalizationSettings = new SettableGlobalizationSettings();

            // Map the standard English function name "SUM" to the French equivalent "SOMME"
            // The third parameter (bidirectional) indicates that the mapping works both ways.
            globalizationSettings.SetLocalFunctionName("SUM", "SOMME", true);

            // Apply the custom globalization settings to the workbook
            workbook.Settings.GlobalizationSettings = globalizationSettings;

            // 5. Verify that the localized name can be retrieved via GetLocalFunctionName
            string localizedName = globalizationSettings.GetLocalFunctionName("SUM");
            Console.WriteLine($"Localized name for 'SUM' is: {localizedName}");

            // 6. Use the localized function name in a formula (in cell B2)
            // The formula will sum the values in A1:A5 using the localized name.
            cells["B2"].Formula = $"=SOMME(A1:A5)";

            // 7. Calculate formulas so that the result is stored in B2
            workbook.CalculateFormula();

            // 8. Output the calculated result to the console
            Console.WriteLine($"Calculated result in B2 (using localized function): {cells["B2"].Value}");

            // 9. Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");

            // 10. Reload the workbook to ensure that the comment text is unchanged
            Workbook reloaded = new Workbook(outputPath);
            Worksheet reloadedSheet = reloaded.Worksheets[0];
            Comment reloadedComment = reloadedSheet.Comments[0]; // The first comment is the one we added

            Console.WriteLine("Reloaded comment details:");
            Console.WriteLine($"Author: {reloadedComment.Author}");
            Console.WriteLine($"Note : {reloadedComment.Note}");

            // Verify that the formula still works after reload
            Cell reloadedResultCell = reloadedSheet.Cells["B2"];
            Console.WriteLine($"Reloaded calculated value in B2: {reloadedResultCell.Value}");

            // Keep console window open when run from IDE
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}
