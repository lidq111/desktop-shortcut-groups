using System;
using System.Runtime.InteropServices;

namespace RemoteShortcutPanel
{
    [StructLayout(LayoutKind.Sequential)]
    internal struct ShellPoint
    {
        internal int X;
        internal int Y;

        internal ShellPoint(int x, int y)
        {
            X = x;
            Y = y;
        }
    }

    [ComImport, Guid("000214E6-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IShellFolder
    {
        [PreserveSig] int ParseDisplayName(IntPtr hwnd, IntPtr bind, IntPtr name,
            IntPtr eaten, out IntPtr item, IntPtr attributes);
        [PreserveSig] int EnumObjects(IntPtr hwnd, uint flags, out IntPtr items);
        [PreserveSig] int BindToObject(IntPtr item, IntPtr bind, ref Guid iid, out IntPtr result);
        [PreserveSig] int BindToStorage(IntPtr item, IntPtr bind, ref Guid iid, out IntPtr result);
        [PreserveSig] int CompareIDs(IntPtr parameter, IntPtr first, IntPtr second);
        [PreserveSig] int CreateViewObject(IntPtr hwnd, ref Guid iid, out IntPtr result);
        [PreserveSig] int GetAttributesOf(uint count, IntPtr items, ref uint attributes);
        [PreserveSig] int GetUIObjectOf(IntPtr hwnd, uint count,
            [MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 1)] IntPtr[] items,
            ref Guid iid, IntPtr reserved, out IntPtr result);
        [PreserveSig] int GetDisplayNameOf(IntPtr item, uint flags, IntPtr result);
        [PreserveSig] int SetNameOf(IntPtr hwnd, IntPtr item, IntPtr name, uint flags, out IntPtr result);
    }

    internal sealed class ShellShortcutItem : IDisposable
    {
        private IntPtr absolute;
        private IntPtr child;
        private IShellFolder folder;

        [DllImport("shell32.dll", ExactSpelling = true)]
        private static extern int SHBindToParent(IntPtr item, ref Guid iid, out IntPtr parent, out IntPtr relative);

        internal ShellShortcutItem(string path)
        {
            absolute = DesktopShell.ParsePath(path);
            try
            {
                var iid = typeof(IShellFolder).GUID;
                IntPtr parent;
                Marshal.ThrowExceptionForHR(SHBindToParent(absolute, ref iid, out parent, out child));
                try { folder = (IShellFolder)Marshal.GetObjectForIUnknown(parent); }
                finally { Marshal.Release(parent); }
            }
            catch
            {
                Dispose();
                throw;
            }
        }

        internal T GetObject<T>(IntPtr window) where T : class
        {
            var iid = typeof(T).GUID;
            IntPtr result;
            Marshal.ThrowExceptionForHR(folder.GetUIObjectOf(window, 1, new[] { child }, ref iid, IntPtr.Zero, out result));
            try { return (T)Marshal.GetObjectForIUnknown(result); }
            finally { Marshal.Release(result); }
        }

        public void Dispose()
        {
            if (folder != null)
            {
                Marshal.ReleaseComObject(folder);
                folder = null;
            }
            if (absolute != IntPtr.Zero)
            {
                Marshal.FreeCoTaskMem(absolute);
                absolute = IntPtr.Zero;
            }
        }
    }
}
