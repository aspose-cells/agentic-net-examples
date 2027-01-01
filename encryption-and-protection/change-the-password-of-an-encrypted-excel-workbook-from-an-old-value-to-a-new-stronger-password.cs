using System;
using Aspose.Cells;

namespace ChangeWorkbookPassword
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   1. Input workbook path (encrypted with the old password)
        ///   2. Old password
        ///   3. New password (stronger)
        ///   4. (Optional) Output workbook path. If omitted, the input file will be overwritten.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: ChangeWorkbookPassword <inputFile> <oldPassword> <newPassword> [outputFile]");
                return;
            }

            string inputPath = args[0];
            string oldPassword = args[1];
            string newPassword = args[2];
            string outputPath = args.Length >= 4 ? args[3] : inputPath;

            try
            {
                // Load the encrypted workbook using the old password.
                LoadOptions loadOptions = new LoadOptions
                {
                    Password = oldPassword
                };

                Workbook workbook = new Workbook(inputPath, loadOptions);
                Console.WriteLine($"Successfully opened workbook \"{inputPath}\" with the provided old password.");

                // Verify that the workbook is indeed encrypted (optional sanity check).
                if (!workbook.Settings.IsEncrypted)
                {
                    Console.WriteLine("Warning: The workbook does not appear to be encrypted. The password may have been removed previously.");
                }

                // Set the new password.
                workbook.Settings.Password = newPassword;
                Console.WriteLine("New password has been set on the workbook.");

                // Save the workbook. The format is inferred from the file extension.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with the new password to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while changing the workbook password:");
                Console.WriteLine(ex.Message);
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}