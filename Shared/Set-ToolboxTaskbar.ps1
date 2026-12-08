function Set-ToolboxTaskbar {
    param(
        [Parameter(Mandatory)]$Window,
        [Parameter(Mandatory)][string]$IconPath,
        [Parameter(Mandatory)][string]$LauncherPath,
        [Parameter(Mandatory)][string]$AppId,
        [Parameter(Mandatory)][string]$DisplayName
    )

    foreach ($path in @($IconPath, $LauncherPath)) {
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "Toolbox taskbar file not found: $path" }
    }

    if (-not ('ToolboxTaskbar.WindowProperties' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;

namespace ToolboxTaskbar {
    [StructLayout(LayoutKind.Sequential, Pack = 4)]
    public struct PropertyKey {
        public Guid FormatId;
        public uint PropertyId;
        public PropertyKey(uint id) {
            FormatId = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3");
            PropertyId = id;
        }
    }

    [StructLayout(LayoutKind.Explicit, Size = 24)]
    public struct PropertyValue {
        [FieldOffset(0)] public ushort Type;
        [FieldOffset(8)] public IntPtr StringValue;
    }

    [ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPropertyStore {
        [PreserveSig] int GetCount(out uint count);
        [PreserveSig] int GetAt(uint index, out PropertyKey key);
        [PreserveSig] int GetValue(ref PropertyKey key, out PropertyValue value);
        [PreserveSig] int SetValue(ref PropertyKey key, ref PropertyValue value);
        [PreserveSig] int Commit();
    }

    public static class WindowProperties {
        [DllImport("shell32.dll", PreserveSig = true)]
        private static extern int SHGetPropertyStoreForWindow(IntPtr hwnd, ref Guid iid, out IPropertyStore store);
        [DllImport("ole32.dll", PreserveSig = true)]
        private static extern int PropVariantClear(ref PropertyValue value);

        private static IPropertyStore Open(IntPtr hwnd) {
            Guid iid = typeof(IPropertyStore).GUID;
            IPropertyStore store;
            Marshal.ThrowExceptionForHR(SHGetPropertyStoreForWindow(hwnd, ref iid, out store));
            return store;
        }

        private static void Set(IPropertyStore store, uint id, string text) {
            PropertyKey key = new PropertyKey(id);
            PropertyValue value = new PropertyValue();
            value.Type = 31;
            value.StringValue = Marshal.StringToCoTaskMemUni(text);
            try { Marshal.ThrowExceptionForHR(store.SetValue(ref key, ref value)); }
            finally { Marshal.ThrowExceptionForHR(PropVariantClear(ref value)); }
        }

        public static void Configure(IntPtr hwnd, string appId, string command, string icon, string displayName) {
            IPropertyStore store = Open(hwnd);
            try {
                Set(store, 2, command);
                Set(store, 3, icon);
                Set(store, 4, displayName);
                Set(store, 5, appId);
                Marshal.ThrowExceptionForHR(store.Commit());
            } finally { Marshal.ReleaseComObject(store); }
        }

        public static string Read(IntPtr hwnd, uint id) {
            IPropertyStore store = Open(hwnd);
            try {
                PropertyKey key = new PropertyKey(id);
                PropertyValue value;
                Marshal.ThrowExceptionForHR(store.GetValue(ref key, out value));
                try { return value.Type == 31 ? Marshal.PtrToStringUni(value.StringValue) : null; }
                finally { Marshal.ThrowExceptionForHR(PropVariantClear(ref value)); }
            } finally { Marshal.ReleaseComObject(store); }
        }
    }
}
'@
    }

    $iconUri = [Uri]::new((Resolve-Path -LiteralPath $IconPath).Path)
    $decoder = [Windows.Media.Imaging.BitmapDecoder]::Create($iconUri, [Windows.Media.Imaging.BitmapCreateOptions]::None, [Windows.Media.Imaging.BitmapCacheOption]::OnLoad)
    if (-not $decoder.Frames.Count) { throw "Toolbox icon contains no frames: $IconPath" }
    $Window.Icon = $decoder.Frames | Sort-Object PixelWidth -Descending | Select-Object -First 1

    $hostPath = [Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
    if ([IO.Path]::GetFileName($hostPath) -notin @('powershell.exe','pwsh.exe')) {
        $hostName = if ($PSVersionTable.PSVersion.Major -ge 6) { 'pwsh.exe' } else { 'powershell.exe' }
        $hostPath = Join-Path $PSHOME $hostName
    }
    if (-not (Test-Path -LiteralPath $hostPath -PathType Leaf)) { throw "PowerShell executable for toolbox relaunch not found: $hostPath" }
    $command = '"{0}" -NoProfile -STA -File "{1}"' -f $hostPath, (Resolve-Path -LiteralPath $LauncherPath).Path
    $iconResource = '{0},0' -f $iconUri.LocalPath
    $handle = [Windows.Interop.WindowInteropHelper]::new($Window).EnsureHandle()
    [ToolboxTaskbar.WindowProperties]::Configure($handle, $AppId, $command, $iconResource, $DisplayName)
}
