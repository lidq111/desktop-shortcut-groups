using System;
using System.ComponentModel;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace RemoteShortcutPanel
{
    [StructLayout(LayoutKind.Sequential)]
    internal struct ShellInvokeCommand
    {
        internal int Size;
        internal uint Mask;
        internal IntPtr Owner;
        internal IntPtr Verb;
        internal IntPtr Parameters;
        internal IntPtr Directory;
        internal int Show;
        internal uint HotKey;
        internal IntPtr Icon;
        internal IntPtr Title;
        internal IntPtr UnicodeVerb;
        internal IntPtr UnicodeParameters;
        internal IntPtr UnicodeDirectory;
        internal IntPtr UnicodeTitle;
        internal ShellPoint Point;
    }

    [ComImport, Guid("000214E4-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IShellContextMenu
    {
        [PreserveSig] int QueryContextMenu(IntPtr menu, uint position, uint first, uint last, uint flags);
        [PreserveSig] int InvokeCommand(ref ShellInvokeCommand command);
        [PreserveSig] int GetCommandString(UIntPtr command, uint flags, IntPtr reserved, IntPtr buffer, uint size);
    }

    [ComImport, Guid("000214F4-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IShellContextMenu2
    {
        [PreserveSig] int QueryContextMenu(IntPtr menu, uint position, uint first, uint last, uint flags);
        [PreserveSig] int InvokeCommand(ref ShellInvokeCommand command);
        [PreserveSig] int GetCommandString(UIntPtr command, uint flags, IntPtr reserved, IntPtr buffer, uint size);
        [PreserveSig] int HandleMenuMsg(uint message, IntPtr wParam, IntPtr lParam);
    }

    [ComImport, Guid("BCFCE0A0-EC17-11D0-8D10-00A0C90F2719"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IShellContextMenu3
    {
        [PreserveSig] int QueryContextMenu(IntPtr menu, uint position, uint first, uint last, uint flags);
        [PreserveSig] int InvokeCommand(ref ShellInvokeCommand command);
        [PreserveSig] int GetCommandString(UIntPtr command, uint flags, IntPtr reserved, IntPtr buffer, uint size);
        [PreserveSig] int HandleMenuMsg(uint message, IntPtr wParam, IntPtr lParam);
        [PreserveSig] int HandleMenuMsg2(uint message, IntPtr wParam, IntPtr lParam, out IntPtr result);
    }

    internal sealed class ShortcutContextMenu : IDisposable
    {
        private const uint FirstCommand = 1;
        private const uint LastCommand = 0x6fff;
        private const uint CanRename = 0x0010;
        private const uint ExtendedVerbs = 0x0100;
        private readonly ShellShortcutItem item;
        private readonly IntPtr owner;
        private IShellContextMenu context;
        private IShellContextMenu2 context2;
        private IShellContextMenu3 context3;

        internal IntPtr Handle { get; private set; }

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr CreatePopupMenu();

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DestroyMenu(IntPtr menu);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern uint TrackPopupMenuEx(IntPtr menu, uint flags, int x, int y, IntPtr owner, IntPtr parameters);

        [DllImport("ole32.dll", ExactSpelling = true)]
        internal static extern int OleFlushClipboard();

        internal ShortcutContextMenu(string path, IntPtr owner, bool extended)
        {
            this.owner = owner;
            item = new ShellShortcutItem(path);
            try
            {
                context = item.GetObject<IShellContextMenu>(owner);
                context3 = context as IShellContextMenu3;
                context2 = context as IShellContextMenu2;
                Handle = CreatePopupMenu();
                if (Handle == IntPtr.Zero)
                    throw new Win32Exception(Marshal.GetLastWin32Error());
                Marshal.ThrowExceptionForHR(context.QueryContextMenu(Handle, 0, FirstCommand, LastCommand,
                    CanRename | (extended ? ExtendedVerbs : 0)));
            }
            catch
            {
                Dispose();
                throw;
            }
        }

        internal uint Show(Point point)
        {
            const uint ReturnCommand = 0x0100;
            const uint RightButton = 0x0002;
            return TrackPopupMenuEx(Handle, ReturnCommand | RightButton, point.X, point.Y, owner, IntPtr.Zero);
        }

        internal string Verb(uint command)
        {
            const int capacity = 128;
            const uint GetUnicodeVerb = 4;
            const uint GetAnsiVerb = 0;
            var buffer = Marshal.AllocCoTaskMem(capacity * 2);
            try
            {
                Marshal.WriteInt16(buffer, 0);
                if (context.GetCommandString((UIntPtr)(command - FirstCommand), GetUnicodeVerb, IntPtr.Zero, buffer, capacity) == 0)
                    return Marshal.PtrToStringUni(buffer);
                Marshal.WriteInt16(buffer, 0);
                if (context.GetCommandString((UIntPtr)(command - FirstCommand), GetAnsiVerb, IntPtr.Zero, buffer, capacity) == 0)
                    return Marshal.PtrToStringAnsi(buffer);
                return String.Empty;
            }
            finally { Marshal.FreeCoTaskMem(buffer); }
        }

        internal void Invoke(uint command, Point point)
        {
            const uint Unicode = 0x00004000;
            const uint PointProvided = 0x20000000;
            var verb = (IntPtr)(command - FirstCommand);
            var request = new ShellInvokeCommand {
                Size = Marshal.SizeOf(typeof(ShellInvokeCommand)),
                Mask = Unicode | PointProvided,
                Owner = owner,
                Verb = verb,
                UnicodeVerb = verb,
                Show = 1,
                Point = new ShellPoint(point.X, point.Y)
            };
            Marshal.ThrowExceptionForHR(context.InvokeCommand(ref request));
        }

        internal bool Forward(ref Message message)
        {
            const int InitializePopup = 0x0117;
            const int MenuChar = 0x0120;
            const int DrawItem = 0x002b;
            const int MeasureItem = 0x002c;
            if (message.Msg != InitializePopup && message.Msg != MenuChar &&
                !((message.Msg == DrawItem || message.Msg == MeasureItem) && message.WParam == IntPtr.Zero))
                return false;

            IntPtr result;
            if (context3 != null &&
                context3.HandleMenuMsg2((uint)message.Msg, message.WParam, message.LParam, out result) == 0)
            {
                message.Result = result;
                return true;
            }
            return message.Msg != MenuChar && context2 != null &&
                context2.HandleMenuMsg((uint)message.Msg, message.WParam, message.LParam) == 0;
        }

        public void Dispose()
        {
            if (Handle != IntPtr.Zero)
            {
                DestroyMenu(Handle);
                Handle = IntPtr.Zero;
            }
            if (context != null)
            {
                context3 = null;
                context2 = null;
                Marshal.ReleaseComObject(context);
                context = null;
            }
            item.Dispose();
        }
    }

    internal static class ShortcutDrag
    {
        [DllImport("shell32.dll", ExactSpelling = true)]
        private static extern int SHDoDragDrop(IntPtr owner,
            System.Runtime.InteropServices.ComTypes.IDataObject data, IntPtr dropSource, uint allowed, out uint effect);

        internal static string[] ReadDroppedPaths(DragEventArgs args)
        {
            if (args.Data == null || (args.AllowedEffect & DragDropEffects.Copy) == 0 ||
                !args.Data.GetDataPresent(DataFormats.FileDrop, false))
                return new string[0];
            return args.Data.GetData(DataFormats.FileDrop, false) as string[] ?? new string[0];
        }

        internal static bool MoveOut(string path, IntPtr owner)
        {
            using (var item = new ShellShortcutItem(path))
            {
                var data = item.GetObject<System.Runtime.InteropServices.ComTypes.IDataObject>(owner);
                try
                {
                    // Explorer moves the Shell item itself, so there is no second deletion by the panel.
                    const int DropAccepted = 0x00040100;
                    uint effect;
                    var result = SHDoDragDrop(owner, data, IntPtr.Zero, (uint)DragDropEffects.Move, out effect);
                    Marshal.ThrowExceptionForHR(result);
                    return result == DropAccepted || effect != 0 || !File.Exists(path);
                }
                finally { Marshal.ReleaseComObject(data); }
            }
        }
    }
}
