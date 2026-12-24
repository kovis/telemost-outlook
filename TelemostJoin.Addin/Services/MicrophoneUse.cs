using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Win32;

namespace TelemostJoin.Addin.Services
{
    /// <summary>
    /// Whether some program holds the microphone right now, i.e. the user is probably on a call.
    /// Asks the audio engine for active capture sessions; the usage times Windows keeps for the
    /// microphone privacy icon are a fallback, since some Windows builds stopped updating them.
    /// Any failure means «not in use», so the alarm behaves as before.
    /// </summary>
    public static class MicrophoneUse
    {
        const string StoreKey = @"Software\Microsoft\Windows\CurrentVersion\CapabilityAccessManager\ConsentStore\microphone";

        public static bool InUse()
        {
            return CaptureActive() || UsageStoreActive();
        }

        /// <summary>Started and not stopped yet. Times are FILETIME values, 0 when unset.</summary>
        public static bool IsActive(long start, long stop)
        {
            return start > 0 && stop == 0;
        }

        static bool CaptureActive()
        {
            IMMDeviceEnumerator devices = null;
            IMMDeviceCollection inputs = null;
            try
            {
                devices = (IMMDeviceEnumerator)new MMDeviceEnumerator();
                if (devices.EnumAudioEndpoints(EDataFlowCapture, DeviceStateActive, out inputs) != 0 || inputs == null) return false;
                uint count;
                if (inputs.GetCount(out count) != 0) return false;
                for (uint i = 0; i < count; i++)
                {
                    IMMDevice device;
                    if (inputs.Item(i, out device) != 0 || device == null) continue;
                    try
                    {
                        if (HasActiveSession(device)) return true;
                    }
                    finally { Marshal.ReleaseComObject(device); }
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("Микрофон", ex);
            }
            finally
            {
                if (inputs != null) Marshal.ReleaseComObject(inputs);
                if (devices != null) Marshal.ReleaseComObject(devices);
            }
            return false;
        }

        static bool HasActiveSession(IMMDevice device)
        {
            Guid iid = typeof(IAudioSessionManager2).GUID;
            object raw;
            if (device.Activate(ref iid, ClsCtxAll, IntPtr.Zero, out raw) != 0 || raw == null) return false;
            var manager = (IAudioSessionManager2)raw;
            IAudioSessionEnumerator sessions = null;
            try
            {
                if (manager.GetSessionEnumerator(out sessions) != 0 || sessions == null) return false;
                int count;
                if (sessions.GetCount(out count) != 0) return false;
                for (int i = 0; i < count; i++)
                {
                    IAudioSessionControl session;
                    if (sessions.GetSession(i, out session) != 0 || session == null) continue;
                    try
                    {
                        int state;
                        if (session.GetState(out state) == 0 && state == AudioSessionStateActive) return true;
                    }
                    finally { Marshal.ReleaseComObject(session); }
                }
                return false;
            }
            finally
            {
                if (sessions != null) Marshal.ReleaseComObject(sessions);
                Marshal.ReleaseComObject(manager);
            }
        }

        static bool UsageStoreActive()
        {
            try
            {
                using (RegistryKey store = Registry.CurrentUser.OpenSubKey(StoreKey))
                {
                    if (store == null) return false;
                    foreach (string name in store.GetSubKeyNames())
                    {
                        if (name == "NonPackaged") continue;
                        using (RegistryKey app = store.OpenSubKey(name))
                        {
                            if (app != null && Active(app)) return true;
                        }
                    }
                    using (RegistryKey desktop = store.OpenSubKey("NonPackaged"))
                    {
                        if (desktop == null) return false;
                        foreach (string name in desktop.GetSubKeyNames())
                        {
                            using (RegistryKey app = desktop.OpenSubKey(name))
                            {
                                if (app != null && Active(app) && Running(name)) return true;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("Микрофон", ex);
            }
            return false;
        }

        static bool Active(RegistryKey app)
        {
            return IsActive(ReadTime(app, "LastUsedTimeStart"), ReadTime(app, "LastUsedTimeStop"));
        }

        static long ReadTime(RegistryKey app, string value)
        {
            object raw = app.GetValue(value);
            if (raw == null) return 0;
            try { return Convert.ToInt64(raw); }
            catch { return 0; }
        }

        /// <summary>
        /// A program that crashed with the microphone open keeps Stop = 0,
        /// so count desktop entries only while their exe is running.
        /// </summary>
        static bool Running(string keyName)
        {
            string exe = Path.GetFileNameWithoutExtension(keyName.Replace('#', '\\'));
            if (string.IsNullOrEmpty(exe)) return false;
            Process[] found = Process.GetProcessesByName(exe);
            try { return found.Length > 0; }
            finally
            {
                foreach (Process p in found) p.Dispose();
            }
        }

        const int EDataFlowCapture = 1;
        const int DeviceStateActive = 1;
        const int ClsCtxAll = 0x17;
        const int AudioSessionStateActive = 1;

        [ComImport, Guid("BCDE0395-E52F-467C-8E3D-C4579291692E")]
        class MMDeviceEnumerator { }

        [ComImport, Guid("A95664D2-9614-4F35-A746-DE8DB63617E6"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IMMDeviceEnumerator
        {
            [PreserveSig] int EnumAudioEndpoints(int dataFlow, int stateMask, out IMMDeviceCollection devices);
        }

        [ComImport, Guid("0BD7A1BE-7A1A-44DB-8397-CC5392387B5E"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IMMDeviceCollection
        {
            [PreserveSig] int GetCount(out uint count);
            [PreserveSig] int Item(uint index, out IMMDevice device);
        }

        [ComImport, Guid("D666063F-1587-4E43-81F1-B948E807363F"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IMMDevice
        {
            [PreserveSig] int Activate(ref Guid iid, int clsCtx, IntPtr activationParams, [MarshalAs(UnmanagedType.IUnknown)] out object instance);
        }

        [ComImport, Guid("77AA99A0-1BD6-484F-8BC7-2C654C9A9B6F"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IAudioSessionManager2
        {
            [PreserveSig] int GetAudioSessionControl(IntPtr sessionGuid, int flags, out IntPtr control);
            [PreserveSig] int GetSimpleAudioVolume(IntPtr sessionGuid, int flags, out IntPtr volume);
            [PreserveSig] int GetSessionEnumerator(out IAudioSessionEnumerator sessions);
        }

        [ComImport, Guid("E2F5BB11-0570-40CA-ACDD-3AA01277DEE8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IAudioSessionEnumerator
        {
            [PreserveSig] int GetCount(out int count);
            [PreserveSig] int GetSession(int index, out IAudioSessionControl session);
        }

        [ComImport, Guid("F4B1A599-7266-4319-A8CA-E70ACB11E8CD"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IAudioSessionControl
        {
            [PreserveSig] int GetState(out int state);
        }
    }
}
