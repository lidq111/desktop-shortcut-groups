using System;
using System.IO;
using Microsoft.Win32;

namespace RemoteShortcutPanel
{
    internal static class DesktopGroupMenu
    {
        private const string KeyPath = @"Software\Classes\DesktopBackground\shell\RemoteShortcutPanel.NewGroup";
        private const string MenuName = "新建桌面分组";

        internal static bool IsEnabled(string launcher)
        {
            using (var command = Registry.CurrentUser.OpenSubKey(KeyPath + @"\command"))
                return command != null && MatchesLauncher(command, launcher);
        }

        internal static void Add(string launcher)
        {
            using (var existing = Registry.CurrentUser.OpenSubKey(KeyPath))
            {
                if (existing != null && !IsEnabled(launcher))
                    throw new IOException("有其他命令占用了这个右键菜单项。");
            }

            using (var entry = Registry.CurrentUser.CreateSubKey(KeyPath))
            {
                using (var command = entry.CreateSubKey("command"))
                    command.SetValue("", QuoteLauncher(launcher), RegistryValueKind.String);
                entry.SetValue("", MenuName, RegistryValueKind.String);
                entry.SetValue("Icon", QuoteLauncher(launcher) + ",0", RegistryValueKind.String);
            }
            DesktopShell.NotifyMenuChanged();
        }

        internal static void Remove(string launcher)
        {
            if (IsEnabled(launcher))
            {
                Registry.CurrentUser.DeleteSubKeyTree(KeyPath, false);
                DesktopShell.NotifyMenuChanged();
            }
        }

        private static bool MatchesLauncher(RegistryKey command, string launcher)
        {
            return String.Equals(command.GetValue("") as string, QuoteLauncher(launcher), StringComparison.OrdinalIgnoreCase);
        }

        private static string QuoteLauncher(string launcher)
        {
            return "\"" + launcher + "\"";
        }
    }
}
