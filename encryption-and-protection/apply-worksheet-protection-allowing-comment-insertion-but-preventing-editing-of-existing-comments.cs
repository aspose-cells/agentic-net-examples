// Title: Protect an Aspose.Cells worksheet in C# to allow new comment insertion while locking existing comments
// Common Searches: Aspose.Cells protect worksheet allow new comments but lock existing comment C# | C# code to enable comment insertion on a protected Excel sheet using Aspose.Cells | Set worksheet protection with comment editing disabled for existing comments in Aspose.Cells .NET | How to lock a comment shape while permitting comment creation in Aspose.Cells | Aspose.Cells worksheet protection settings to allow object editing only for comments
// Tags: worksheet protection with comment insertion Aspose.Cells | lock comment shape IsLocked Aspose.Cells C# | allow editing objects only Aspose.Cells protection | password protected worksheet Aspose.Cells .NET | add unlocked comment after sheet protection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing; // Required for CommentShape

namespace WorksheetProtectionExample
{
    // The example creates a workbook, adds a locked comment to cell A1, configures the Protection object to allow object editing (which includes comments) while disabling other edits, applies a password, adds a new unlocked comment to cell B2 after protection, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some data
                worksheet.Cells["A1"].PutValue("Original Data");
                worksheet.Cells["B1"].PutValue("More Data");

                // -------------------------------------------------
                // 1. Add an existing comment that should be locked
                // -------------------------------------------------
                int commentIndex = worksheet.Comments.Add("A1");
                Comment existingComment = worksheet.Comments[commentIndex];
                existingComment.Note = "This comment is locked and cannot be edited.";

                // Lock the comment shape so it cannot be edited when the sheet is protected
                existingComment.CommentShape.IsLocked = true;

                // -------------------------------------------------
                // 2. Configure worksheet protection options
                // -------------------------------------------------
                Protection protection = worksheet.Protection;

                // Allow inserting/editing objects (comments are objects)
                protection.AllowEditingObject = true;

                // Disallow all other editing actions
                protection.AllowEditingContent = false;
                protection.AllowFormattingCell = false;
                protection.AllowFormattingColumn = false;
                protection.AllowFormattingRow = false;
                protection.AllowInsertingColumn = false;
                protection.AllowInsertingRow = false;
                protection.AllowInsertingHyperlink = false;
                protection.AllowDeletingColumn = false;
                protection.AllowDeletingRow = false;
                protection.AllowSorting = false;
                protection.AllowFiltering = false;
                protection.AllowUsingPivotTable = false;
                protection.AllowSelectingLockedCell = true;
                protection.AllowSelectingUnlockedCell = true;

                // Set a password (optional but recommended)
                string password = "SecurePwd123!";
                protection.Password = password;

                // Apply protection to the worksheet (oldPassword is not needed, pass null)
                worksheet.Protect(ProtectionType.All, password, null);

                // -------------------------------------------------
                // 3. Demonstrate that a new comment can be added after protection
                // -------------------------------------------------
                int newCommentIdx = worksheet.Comments.Add("B2");
                Comment newComment = worksheet.Comments[newCommentIdx];
                newComment.Note = "This is a newly added comment after protection.";
                // New comments are unlocked by default, allowing the user to edit them later if needed

                // -------------------------------------------------
                // 4. Save the workbook
                // -------------------------------------------------
                string outputPath = "WorksheetProtection_CommentInsert.xlsx";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath)) ?? Directory.GetCurrentDirectory();
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Existing comment is locked; new comments can be inserted.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
