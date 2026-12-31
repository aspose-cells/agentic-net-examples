using System;
using System.IO;
using Aspose.Cells;

namespace ChangeWriteProtectionPassword
{
    class Program
    {
        /// <summary>
        /// Changes the "password to modify" (write‑protection password) of an existing Excel workbook.
        /// The workbook content is left untouched – only the write‑protection settings are updated.
        /// </summary>
        /// <param name="args">
        /// Expected arguments:
        ///   0 - Input workbook file path (required)
        ///   1 - New password to set (required)
        ///   2 - Old password (optional, used only for validation)
        ///   3 - Output workbook file path (optional, defaults to input path with suffix "_updated")
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // ---------- Validate arguments ----------
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: ChangeWriteProtectionPassword <inputFile> <newPassword> [oldPassword] [outputFile]");
                    return;
                }

                string inputPath = args[0];
                string newPassword = args[1];
                string oldPassword = args.Length >= 3 ? args[2] : null;
                string outputPath = args.Length >= 4 ? args[3] : GetDefaultOutputPath(inputPath);

                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // ---------- Load the workbook ----------
                // Write‑protection does not prevent opening, so a simple constructor is sufficient.
                Workbook workbook = new Workbook(inputPath);

                // ---------- Access write‑protection settings ----------
                WriteProtection writeProtection = workbook.Settings.WriteProtection;

                // If an old password is supplied, validate it before changing.
                if (!string.IsNullOrEmpty(oldPassword))
                {
                    bool isValid = writeProtection.ValidatePassword(oldPassword);
                    if (!isValid)
                    {
                        Console.WriteLine("Error: The supplied old password is not valid for this workbook.");
                        return;
                    }
                    Console.WriteLine("Old password validated successfully.");
                }

                // Change the password. Setting the Password property updates the write‑protection record.
                writeProtection.Password = newPassword;
                Console.WriteLine($"Write‑protection password has been changed to \"{newPassword}\".");

                // ---------- Save the workbook ----------
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected exception is reported to the console.
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Generates a default output file name by inserting "_updated" before the extension.
        /// Example: "Report.xlsx" -> "Report_updated.xlsx"
        /// </summary>
        private static string GetDefaultOutputPath(string inputPath)
        {
            string directory = Path.GetDirectoryName(inputPath);
            string filenameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
            string extension = Path.GetExtension(inputPath);
            return Path.Combine(directory, $"{filenameWithoutExt}_updated{extension}");
        }
    }
}