// Title: Load locale‑specific custom GlobalizationSettings from a JSON configuration and apply them to an Aspose.Cells workbook (C#)
// Common Searches: how to load a JSON file that maps locale codes to GlobalizationSettings classes in Aspose.Cells C# | apply Russian boolean and error string localization in an Excel workbook using Aspose.Cells | create a default globalization configuration file for Aspose.Cells and override settings at runtime | instantiate a GlobalizationSettings subclass via reflection based on locale identifier in .NET | save an Aspose.Cells workbook with locale‑specific globalization settings from a command line argument
// Tags: JSON locale mapping to Aspose.Cells GlobalizationSettings | custom GlobalizationSettings subclasses for locale-specific Excel output | reflection-based instantiation of GlobalizationSettings in C# | Russian error message localization in Aspose.Cells workbooks | dynamic workbook globalization settings via configuration file

using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace GlobalizationConfigDemo
{
    // Custom globalization for English (default)
    // The sample creates a JSON configuration that maps locale identifiers (e.g., "en-US", "ru-RU") to fully‑qualified custom GlobalizationSettings class names. It ensures the file exists, reads the mapping, selects a locale from command‑line arguments (defaulting to en‑US), and uses reflection to instantiate the appropriate GlobalizationSettings subclass. The instance is assigned to Workbook.Settings.GlobalizationSettings, demonstrating localized boolean and error strings, and the workbook is saved as Demo_<locale>.xlsx.
    public class CustomGlobalizationSettingsEn : GlobalizationSettings
    {
        public override string GetBooleanValueString(bool bv)
        {
            return bv ? "TRUE" : "FALSE";
        }

        public override string GetErrorValueString(string err)
        {
            // Keep default English error strings
            return base.GetErrorValueString(err);
        }
    }

    // Custom globalization for Russian
    public class CustomGlobalizationSettingsRu : GlobalizationSettings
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

    class Program
    {
        // Path to the JSON configuration file
        private const string ConfigFilePath = "globalizationConfig.json";

        static void Main(string[] args)
        {
            try
            {
                // 1. Ensure configuration file exists
                EnsureConfigFile();

                // 2. Load mapping from file
                var localeMap = LoadLocaleMapping();

                // 3. Determine locale to use (argument or default)
                string locale = args.Length > 0 ? args[0] : "en-US";
                Console.WriteLine($"Requested locale: {locale}");

                // 4. Resolve the corresponding GlobalizationSettings type
                if (!localeMap.TryGetValue(locale, out string typeName))
                {
                    Console.WriteLine($"Locale '{locale}' not found in configuration. Falling back to default (en-US).");
                    locale = "en-US";
                    typeName = localeMap[locale];
                }

                GlobalizationSettings settingsInstance = CreateSettingsInstance(typeName);
                if (settingsInstance == null)
                {
                    Console.WriteLine($"Failed to create instance of type '{typeName}'. Using default settings.");
                    settingsInstance = new GlobalizationSettings();
                }

                // 5. Create a workbook and apply the custom globalization settings
                Workbook workbook = new Workbook();
                workbook.Settings.GlobalizationSettings = settingsInstance;

                // 6. Populate some cells to demonstrate the effect
                Cells cells = workbook.Worksheets[0].Cells;
                cells[0, 0].PutValue(true);   // Boolean true
                cells[0, 1].PutValue(false);  // Boolean false

                string[] errors = new[] { "#NAME?", "#DIV/0!", "#REF!", "#VALUE!", "#N/A", "#NUM!", "#NULL!" };
                for (int i = 0; i < errors.Length; i++)
                {
                    cells[0, i + 2].PutValue(errors[i]);
                }

                // 7. Output the string representation of each cell
                Console.WriteLine("Cell values after applying globalization settings:");
                for (int i = 0; i < errors.Length + 2; i++)
                {
                    Console.WriteLine($"Cell[0,{i}]: {cells[0, i].StringValue}");
                }

                // 8. Save the workbook for visual verification
                string outputFile = $"Demo_{locale}.xlsx";
                workbook.Save(outputFile);
                Console.WriteLine($"Workbook saved as '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Creates the configuration file with default mappings if it does not exist
        private static void EnsureConfigFile()
        {
            if (File.Exists(ConfigFilePath))
                return;

            var defaultMap = new Dictionary<string, string>
            {
                { "en-US", typeof(CustomGlobalizationSettingsEn).FullName },
                { "ru-RU", typeof(CustomGlobalizationSettingsRu).FullName }
            };

            string json = JsonSerializer.Serialize(defaultMap, new JsonSerializerOptions { WriteIndented = true });
            File.WriteAllText(ConfigFilePath, json);
            Console.WriteLine($"Created default configuration file at '{ConfigFilePath}'.");
        }

        // Loads the locale-to-type mapping from the JSON file
        private static Dictionary<string, string> LoadLocaleMapping()
        {
            try
            {
                string json = File.ReadAllText(ConfigFilePath);
                var map = JsonSerializer.Deserialize<Dictionary<string, string>>(json);
                if (map == null)
                    throw new InvalidOperationException("Configuration file deserialized to null.");
                return map;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading configuration file: {ex.Message}");
                throw;
            }
        }

        // Instantiates a GlobalizationSettings derived class given its full type name
        private static GlobalizationSettings CreateSettingsInstance(string typeFullName)
        {
            try
            {
                // Search in the currently executing assembly first
                Type type = Type.GetType(typeFullName) ??
                            Assembly.GetExecutingAssembly().GetType(typeFullName);

                if (type == null)
                {
                    Console.WriteLine($"Type '{typeFullName}' not found in loaded assemblies.");
                    return null;
                }

                if (!typeof(GlobalizationSettings).IsAssignableFrom(type))
                {
                    Console.WriteLine($"Type '{typeFullName}' does not inherit from GlobalizationSettings.");
                    return null;
                }

                return (GlobalizationSettings)Activator.CreateInstance(type);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to instantiate type '{typeFullName}': {ex.Message}");
                return null;
            }
        }
    }
}
