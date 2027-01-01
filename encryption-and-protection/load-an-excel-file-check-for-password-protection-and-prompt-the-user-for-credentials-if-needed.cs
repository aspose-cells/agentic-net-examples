// Title: C# console application to open an Excel file with Aspose.Cells, detect password protection, and request a password interactively
// Common Searches: how to open a password protected .xlsx file using Aspose.Cells in a C# console app | detect if an Excel workbook is protected with a password before loading with Aspose.Cells | prompt for masked password input in .NET when opening an encrypted Excel workbook | reload an Excel workbook using LoadOptions.Password in Aspose.Cells C# | list worksheet names after opening a protected Excel file with Aspose.Cells
// Tags: Aspose.Cells load encrypted workbook C# | Workbook.IsWorkbookProtectedWithPassword property | LoadOptions.Password usage for protected Excel | masked password entry console .NET | enumerate worksheet names Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample prompts the user for an Excel file path, attempts to open it with Aspose.Cells, checks Workbook.IsWorkbookProtectedWithPassword, asks for a masked password if needed, reloads the workbook using LoadOptions.Password, and finally enumerates all worksheet names.
class Program
{
    static void Main()
    {
        // Prompt for the Excel file path
        Console.Write("Enter the full path to the Excel file: ");
        string filePath = Console.ReadLine()?.Trim();

        if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
        {
            Console.WriteLine("Error: The specified file does not exist.");
            return;
        }

        Workbook workbook = null;

        // Attempt to load the workbook without a password first
        try
        {
            workbook = new Workbook(filePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        // Check if the workbook is password protected
        if (workbook.IsWorkbookProtectedWithPassword)
        {
            Console.WriteLine("The workbook is password protected.");

            // Prompt the user for the password (masked input)
            Console.Write("Enter password: ");
            string password = ReadPassword();

            // Reload the workbook using the supplied password
            try
            {
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                loadOptions.Password = password;
                workbook = new Workbook(filePath, loadOptions);
                Console.WriteLine("Workbook opened successfully with the provided password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unable to open workbook with the supplied password: {ex.Message}");
                return;
            }
        }
        else
        {
            Console.WriteLine("The workbook is not password protected.");
        }

        // Example operation: list all worksheet names
        Console.WriteLine("\nWorksheets in the workbook:");
        foreach (Worksheet ws in workbook.Worksheets)
        {
            Console.WriteLine($"- {ws.Name}");
        }

        // Keep console window open
        Console.WriteLine("\nPress any key to exit...");
        Console.ReadKey();
    }

    // Reads password from console without echoing characters
    private static string ReadPassword()
    {
        string password = string.Empty;
        ConsoleKeyInfo keyInfo;

        while (true)
        {
            keyInfo = Console.ReadKey(intercept: true);

            if (keyInfo.Key == ConsoleKey.Enter)
            {
                Console.WriteLine();
                break;
            }
            else if (keyInfo.Key == ConsoleKey.Backspace)
            {
                if (password.Length > 0)
                {
                    password = password.Substring(0, password.Length - 1);
                    Console.Write("\b \b");
                }
            }
            else if (!char.IsControl(keyInfo.KeyChar))
            {
                password += keyInfo.KeyChar;
                Console.Write("*");
            }
        }

        return password;
    }
}
