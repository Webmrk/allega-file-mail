using Microsoft.Win32;

namespace AllegaFileGrandi
{
    /// <summary>Ricorda le ultime scelte in HKCU\Software\AllegaFileGrandi.</summary>
    internal static class Settings
    {
        const string Key = @"Software\AllegaFileGrandi";
        public static string Get(string name, string def)
        {
            try { using (var k = Registry.CurrentUser.OpenSubKey(Key)) return k?.GetValue(name) as string ?? def; }
            catch { return def; }
        }
        public static void Set(string name, string value)
        {
            try { using (var k = Registry.CurrentUser.CreateSubKey(Key)) k.SetValue(name, value ?? ""); }
            catch { }
        }
    }
}
