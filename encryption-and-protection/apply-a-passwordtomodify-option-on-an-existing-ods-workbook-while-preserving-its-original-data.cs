// Title: Apply a write‑protection password to an existing ODS workbook using Aspose.Cells for .NET
// Common Searches: how to add a modify password to an ODS file using Aspose.Cells in C# | Aspose.Cells C# set write protection on existing ODS workbook without encrypting | preserve original data while applying password‑to‑modify to ODS with Aspose.Cells | C# code example for applying write‑protection password to ODS using Aspose.Cells | overwrite ODS file with modify protection using Aspose.Cells .NET
// Tags: apply write‑protection password to ODS workbook Aspose.Cells | modify protection for ODS files using .NET API | preserve ODS content while setting write protection | Aspose.Cells Workbook.Settings.WriteProtection usage | save ODS format after applying password to modify

using System;
using Aspose.Cells;

namespace ApplyPasswordToModifyOds
{
    // Loads an existing ODS workbook, assigns a write‑protection password via Workbook.Settings.WriteProtection.Password, and saves the file back in ODS format, keeping all original data intact.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source ODS file (required).
        /// args[1] - Password to set for modify protection (required).
        /// args[2] - (Optional) Path for the output ODS file. If omitted, the source file is overwritten.
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ApplyPasswordToModifyOds <source.ods> <password> [output.ods]");
                return;
            }

            string sourcePath = args[0];
            string modifyPassword = args[1];
            string outputPath = args.Length >= 3 ? args[2] : sourcePath;

            try
            {
                // Load the existing ODS workbook.
                // Aspose.Cells automatically detects the format from the file extension.
                Workbook workbook = new Workbook(sourcePath);

                // Apply write‑protection (password‑to‑modify) using the WriteProtection object.
                // This does NOT encrypt the file; it only prevents modifications without the password.
                workbook.Settings.WriteProtection.Password = modifyPassword;

                // Save the workbook back as ODS, preserving all original data.
                workbook.Save(outputPath, SaveFormat.Ods);

                Console.WriteLine($"Password‑to‑modify applied successfully.");
                Console.WriteLine($"Source : {sourcePath}");
                Console.WriteLine($"Output : {outputPath}");
                Console.WriteLine($"Password: {modifyPassword}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while applying the password to modify:");
                Console.WriteLine(ex.Message);
                // For debugging purposes, you may want to output the stack trace.
                // Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
