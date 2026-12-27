using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32.SafeHandles;

public sealed class DocxPublishConflictException : InvalidOperationException
{
    public DocxPublishConflictException(string message) : base(message) { }
}

// The target stays write/delete-locked through hash validation and detachment.
// Neither rename replaces an existing name. A competing creator wins, never loses data.
public sealed class DocxPublishFiles : IDisposable
{
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct RenameInfo
    {
        public int ReplaceIfExists;
        public IntPtr RootDirectory;
        public int FileNameLength;
        public char FileName;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFileW(string path, uint access, uint share,
        IntPtr security, uint disposition, uint flags, IntPtr template);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool SetFileInformationByHandle(SafeFileHandle file, int infoClass,
        IntPtr info, uint size);

    private readonly string targetPath;
    private readonly string stagedPath;
    private readonly string recoveryPath;
    private FileStream original;
    private FileStream staged;
    private bool stageCreated;
    private bool detached;
    private bool published;
    private bool disposed;

    private static FileStream OpenLocked(string path, bool create)
    {
        // GENERIC_READ | DELETE; staged files also need GENERIC_WRITE | WRITE_DAC.
        uint access = create ? 0xC0050000u : 0x80010000u;
        SafeFileHandle handle = CreateFileW(path, access, create ? 0u : 1u,
            IntPtr.Zero, create ? 1u : 3u, 0x80u, IntPtr.Zero);
        if (handle.IsInvalid)
        {
            int error = Marshal.GetLastWin32Error();
            handle.Dispose();
            throw new IOException("Could not lock " + path + ": " + new Win32Exception(error).Message);
        }
        try { return new FileStream(handle, create ? FileAccess.ReadWrite : FileAccess.Read); }
        catch { handle.Dispose(); throw; }
    }

    private static void Rename(FileStream file, string destination)
    {
        byte[] name = Encoding.Unicode.GetBytes(destination);
        int nameOffset = (int)Marshal.OffsetOf(typeof(RenameInfo), "FileName");
        int size = Math.Max(Marshal.SizeOf(typeof(RenameInfo)), nameOffset + name.Length + 2);
        IntPtr info = Marshal.AllocHGlobal(size);
        try
        {
            // FileRenameInfo (3), ReplaceIfExists = false, absolute destination.
            Marshal.WriteInt32(info, 0);
            Marshal.WriteIntPtr(info, (int)Marshal.OffsetOf(typeof(RenameInfo), "RootDirectory"), IntPtr.Zero);
            Marshal.WriteInt32(info, (int)Marshal.OffsetOf(typeof(RenameInfo), "FileNameLength"), name.Length);
            Marshal.Copy(name, 0, IntPtr.Add(info, nameOffset), name.Length);
            // Win32's DOS-path conversion also reads a terminating UTF-16 null.
            Marshal.WriteInt16(info, nameOffset + name.Length, 0);
            if (!SetFileInformationByHandle(file.SafeFileHandle, 3, info, (uint)size))
                throw new IOException("Could not rename to " + destination + ": " +
                    new Win32Exception(Marshal.GetLastWin32Error()).Message);
        }
        finally { Marshal.FreeHGlobal(info); }
    }

    public DocxPublishFiles(string target, string source, string expectedHash)
    {
        targetPath = Path.GetFullPath(target);
        string directory = Path.GetDirectoryName(targetPath);
        stagedPath = Path.Combine(directory, ".docxtool-publish-" + Guid.NewGuid().ToString("N") + ".tmp");
        recoveryPath = Path.Combine(directory, ".docxtool-original-" + Guid.NewGuid().ToString("N") + ".docx");
        try
        {
            original = OpenLocked(targetPath, false);
            FileAttributes attributes = File.GetAttributes(targetPath);
            if ((attributes & FileAttributes.ReparsePoint) != 0)
                throw new IOException("Publishing through a reparse point is unsupported; use a regular local copy.");
            if ((attributes & FileAttributes.ReadOnly) != 0)
                throw new IOException("The document is read-only; refusing to replace it.");
            staged = OpenLocked(stagedPath, true);
            stageCreated = true;
            // Do not broaden a document's DACL to its parent's inherited permissions.
            FileSecurity permissions = File.GetAccessControl(targetPath, AccessControlSections.Access);
            // Mark the loaded DACL as modified so FileStream actually persists it.
            permissions.SetAccessRuleProtection(permissions.AreAccessRulesProtected, true);
            staged.SetAccessControl(permissions);
            using (FileStream input = File.Open(source, FileMode.Open, FileAccess.Read, FileShare.Read))
                input.CopyTo(staged);
            staged.Flush(true);
            if (!String.IsNullOrEmpty(expectedHash))
            {
                string actual;
                using (SHA256 hash = SHA256.Create())
                    actual = BitConverter.ToString(hash.ComputeHash(original)).Replace("-", "");
                if (!String.Equals(actual, expectedHash, StringComparison.OrdinalIgnoreCase))
                    throw new DocxPublishConflictException("The document changed after verification; refusing to replace it.");
            }
        }
        catch { Dispose(); throw; }
    }

    public void Commit()
    {
        if (disposed) throw new ObjectDisposedException("DocxPublishFiles");
        if (published || detached) throw new InvalidOperationException("Publication already attempted.");
        Rename(original, recoveryPath);
        detached = true;
        try
        {
            Rename(staged, targetPath);
            published = true;
        }
        catch
        {
            try { Rename(original, targetPath); detached = false; }
            catch
            {
                throw new DocxPublishConflictException("Publication refused; the target could not be restored without " +
                    "replacing another file. Original document preserved at " + recoveryPath + ".");
            }
            throw;
        }
    }

    public void Dispose()
    {
        if (disposed) return;
        disposed = true;
        if (staged != null) { staged.Dispose(); staged = null; }
        if (original != null) { original.Dispose(); original = null; }
        // Never remove the recovery copy after an unsuccessful rollback.
        string cleanup = published ? recoveryPath : (stageCreated ? stagedPath : null);
        if (cleanup != null)
        {
            try { File.Delete(cleanup); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }
}
