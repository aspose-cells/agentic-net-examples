// Title: Hide or Remove Excel Cell Comments Based on User Consent with Aspose.Cells for .NET
// Common Searches: how to hide Excel cell comments programmatically using Aspose.Cells C# when user has not given consent | remove visible comments from a worksheet before saving with Aspose.Cells .NET | set comment IsVisible property based on privacy flag in Aspose.Cells C# | Aspose.Cells hide comments for specific cells according to user privacy settings | filter out Excel comments that are visible prior to workbook save using Aspose.Cells
// Tags: Aspose.Cells comment visibility control | C# hide Excel comments based on consent | remove Excel comments prior to workbook save Aspose.Cells | privacy compliant comment management in .NET | Aspose.Cells IsVisible property example

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace CommentPrivacyDemo
{
    // Demonstrates creating an Excel workbook with Aspose.Cells, adding a comment to a cell, toggling its IsVisible flag according to a user‑consent variable, and iterating through all comments to delete any that remain visible before saving the file, ensuring privacy compliance.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "CommentPrivacyDemo.xlsx";

            // Simulated user privacy consent (in a real scenario this would come from your application logic)
            bool userHasConsentedToShowComments = false;

            // Create a new workbook and get the first worksheet
            Workbook workbook;
            try
            {
                workbook = new Workbook();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create workbook: {ex.Message}");
                return;
            }

            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Add some sample data
            sheet.Cells["A1"].PutValue("Employee");
            sheet.Cells["B1"].PutValue("Salary");
            sheet.Cells["A2"].PutValue("John Doe");
            sheet.Cells["B2"].PutValue(75000);
            sheet.Cells["A3"].PutValue("Jane Smith");
            sheet.Cells["B3"].PutValue(82000);

            // ------------------------------------------------------------
            // Create a comment on cell B2
            // ------------------------------------------------------------
            int commentIndex = sheet.Comments.Add("B2");
            Comment comment = sheet.Comments[commentIndex];
            comment.Note = "Confidential salary information.";
            comment.Author = "HR Department";

            // Set visibility based on user consent
            try
            {
                comment.IsVisible = userHasConsentedToShowComments;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unable to set comment visibility: {ex.Message}");
            }

            Console.WriteLine($"Comment created on cell B2 with visibility set to {(userHasConsentedToShowComments ? "Visible" : "Hidden")}.");

            // ------------------------------------------------------------
            // Enforce privacy before saving: remove any visible comments
            // ------------------------------------------------------------
            for (int i = 0; i < sheet.Comments.Count; i++)
            {
                Comment c = sheet.Comments[i];
                bool isVisible = true;
                try
                {
                    isVisible = c.IsVisible;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error checking visibility for comment at index {i}: {ex.Message}");
                }

                if (isVisible)
                {
                    // Determine cell address for logging
                    string cellAddress = CellsHelper.CellIndexToName(c.Row, c.Column);
                    sheet.Comments.RemoveAt(i);
                    i--; // Adjust index after removal
                    Console.WriteLine($"Removed visible comment from cell {cellAddress} to respect privacy.");
                }
            }

            // Ensure the output directory exists
            try
            {
                string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error preparing output directory: {ex.Message}");
            }

            // Save the workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}
