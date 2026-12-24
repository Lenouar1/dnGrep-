using System;
using System.Collections.Concurrent;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace dnGREP.Common
{
    /// <summary>
    /// Detects volumes attached over USB. Windows often reports USB flash disks as
    /// <see cref="DriveType.Fixed"/>, so <see cref="DriveInfo.DriveType"/> alone is not enough.
    /// </summary>
    internal static class UsbVolume
    {
        private const uint IoctlStorageQueryProperty = 0x002D1400;
        private const uint FileShareRead = 0x00000001;
        private const uint FileShareWrite = 0x00000002;
        private const uint OpenExisting = 3;
        private const int BusTypeUsb = 7;

        private static readonly ConcurrentDictionary<string, bool> usbRootCache = new(StringComparer.OrdinalIgnoreCase);

        public static bool IsUsbRoot(string? root)
        {
            if (string.IsNullOrWhiteSpace(root) || !OperatingSystem.IsWindows())
            {
                return false;
            }

            string key = root.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            if (key.Length == 2 && key[1] == ':')
            {
                return usbRootCache.GetOrAdd(key, QueryUsbBus);
            }

            return false;
        }

        private static bool QueryUsbBus(string driveRoot)
        {
            string devicePath = @"\\.\" + driveRoot;
            using SafeFileHandle handle = CreateFile(devicePath, 0, FileShareRead | FileShareWrite,
                IntPtr.Zero, OpenExisting, 0, IntPtr.Zero);
            if (handle.IsInvalid)
            {
                return false;
            }

            STORAGE_PROPERTY_QUERY query = new()
            {
                PropertyId = 0,
                QueryType = 0,
            };

            if (!DeviceIoControl(handle, IoctlStorageQueryProperty, ref query, Marshal.SizeOf<STORAGE_PROPERTY_QUERY>(),
                out STORAGE_DEVICE_DESCRIPTOR descriptor, Marshal.SizeOf<STORAGE_DEVICE_DESCRIPTOR>(),
                out _, IntPtr.Zero))
            {
                return false;
            }

            return descriptor.BusType == BusTypeUsb;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct STORAGE_PROPERTY_QUERY
        {
            public int PropertyId;
            public int QueryType;
            public byte AdditionalParameters;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct STORAGE_DEVICE_DESCRIPTOR
        {
            public uint Version;
            public uint Size;
            public byte DeviceType;
            public byte DeviceTypeModifier;
            public byte RemovableMedia;
            public byte CommandQueueing;
            public uint VendorIdOffset;
            public uint ProductIdOffset;
            public uint ProductRevisionOffset;
            public uint SerialNumberOffset;
            public int BusType;
            public uint RawPropertiesLength;
        }

        [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern SafeFileHandle CreateFile(string lpFileName, uint dwDesiredAccess, uint dwShareMode,
            IntPtr lpSecurityAttributes, uint dwCreationDisposition, uint dwFlagsAndAttributes, IntPtr hTemplateFile);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool DeviceIoControl(SafeFileHandle hDevice, uint dwIoControlCode,
            ref STORAGE_PROPERTY_QUERY lpInBuffer, int nInBufferSize, out STORAGE_DEVICE_DESCRIPTOR lpOutBuffer,
            int nOutBufferSize, out int lpBytesReturned, IntPtr lpOverlapped);
    }
}
