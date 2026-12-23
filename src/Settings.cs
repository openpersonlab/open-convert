using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Text;

namespace OpenConvert
{
    public sealed class AppSettings
    {
        public ConversionPreset Preset;
        public bool IncludeBookmarks;
        public bool OverwriteExisting;
        public bool UseCustomOutputDir;
        public string CustomOutputDir;

        public AppSettings()
        {
            Preset = ConversionPreset.UltraLight;
            IncludeBookmarks = false;
            OverwriteExisting = false;
            UseCustomOutputDir = false;
            CustomOutputDir = string.Empty;
        }

        public ConversionOptions ToOptions()
        {
            ConversionOptions opt = new ConversionOptions();
            opt.Preset = Preset;
            opt.IncludeBookmarks = IncludeBookmarks;
            opt.OverwriteExisting = OverwriteExisting;
            opt.UseCustomOutputDir = UseCustomOutputDir;
            opt.CustomOutputDir = CustomOutputDir ?? string.Empty;
            return opt;
        }

        public void ApplyFrom(ConversionOptions opt)
        {
            if (opt == null)
            {
                return;
            }
            Preset = opt.Preset;
            IncludeBookmarks = opt.IncludeBookmarks;
            OverwriteExisting = opt.OverwriteExisting;
            UseCustomOutputDir = opt.UseCustomOutputDir;
            CustomOutputDir = opt.CustomOutputDir ?? string.Empty;
        }

        private static string GetSettingsPath()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            return Path.Combine(Path.Combine(appData, "OpenConvert"), "settings.ini");
        }

        public static AppSettings Load()
        {
            AppSettings settings = new AppSettings();
            string path = GetSettingsPath();
            if (!File.Exists(path))
            {
                return settings;
            }

            try
            {
                string[] lines = File.ReadAllLines(path, Encoding.UTF8);
                for (int i = 0; i < lines.Length; i++)
                {
                    string line = lines[i];
                    if (string.IsNullOrEmpty(line) || line.StartsWith("#", StringComparison.Ordinal))
                    {
                        continue;
                    }

                    int sep = line.IndexOf('=');
                    if (sep <= 0)
                    {
                        continue;
                    }

                    string key = line.Substring(0, sep).Trim();
                    string val = line.Substring(sep + 1).Trim();

                    // 구버전 Preset=1(표준)이 Word 경량 모드로 오인되지 않도록 Mode 키만 로드
                    if (string.Equals(key, "Mode", StringComparison.OrdinalIgnoreCase))
                    {
                        int parsed;
                        if (int.TryParse(val, out parsed) && Enum.IsDefined(typeof(ConversionPreset), parsed))
                        {
                            settings.Preset = (ConversionPreset)parsed;
                        }
                    }
                    else if (string.Equals(key, "IncludeBookmarks", StringComparison.OrdinalIgnoreCase))
                    {
                        bool b;
                        if (bool.TryParse(val, out b))
                        {
                            settings.IncludeBookmarks = b;
                        }
                    }
                    else if (string.Equals(key, "OverwriteExisting", StringComparison.OrdinalIgnoreCase))
                    {
                        bool b;
                        if (bool.TryParse(val, out b))
                        {
                            settings.OverwriteExisting = b;
                        }
                    }
                    else if (string.Equals(key, "UseCustomOutputDir", StringComparison.OrdinalIgnoreCase))
                    {
                        bool b;
                        if (bool.TryParse(val, out b))
                        {
                            settings.UseCustomOutputDir = b;
                        }
                    }
                    else if (string.Equals(key, "CustomOutputDir", StringComparison.OrdinalIgnoreCase))
                    {
                        settings.CustomOutputDir = val;
                    }
                }
            }
            catch
            {
                // 설정 파일 손상 시 기본값으로 안전 복구
            }

            return settings;
        }

        public void Save()
        {
            try
            {
                string path = GetSettingsPath();
                string dir = Path.GetDirectoryName(path);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }

                StringBuilder sb = new StringBuilder();
                sb.AppendLine("Mode=" + ((int)Preset).ToString());
                sb.AppendLine("IncludeBookmarks=" + IncludeBookmarks.ToString());
                sb.AppendLine("OverwriteExisting=" + OverwriteExisting.ToString());
                sb.AppendLine("UseCustomOutputDir=" + UseCustomOutputDir.ToString());
                sb.AppendLine("CustomOutputDir=" + (CustomOutputDir ?? string.Empty));

                File.WriteAllText(path, sb.ToString(), new UTF8Encoding(false));
            }
            catch
            {
                // 설정 저장 실패는 변환 동작을 막지 않음
            }
        }

        public static Image LoadEmbeddedSymbol()
        {
            try
            {
                Assembly asm = Assembly.GetExecutingAssembly();
                using (Stream stream = asm.GetManifestResourceStream("OpenConvert.symbol.png"))
                {
                    if (stream == null)
                    {
                        return null;
                    }
                    using (Image temp = Image.FromStream(stream))
                    {
                        return new Bitmap(temp);
                    }
                }
            }
            catch
            {
                return null;
            }
        }
    }
}
