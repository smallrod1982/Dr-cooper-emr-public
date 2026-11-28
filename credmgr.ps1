# Read/write helpers for Windows Credential Manager (generic credentials),
# without ever printing/logging the password. Dot-source this from other
# scripts. Used by save_dimaxis_credential.ps1 (manual save) and
# credprompt.ps1 (GUI popup save on a new machine) for writes, and by
# dimaxis_sql_export.ps1 for reads.

if (-not ('CredMgrNative.Native' -as [type])) {
Add-Type -Namespace CredMgrNative -Name Native -MemberDefinition @'
[DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
public static extern bool CredRead(string target, uint type, uint flags, out IntPtr credentialPtr);

[DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
public static extern bool CredWrite(ref CREDENTIAL userCredential, uint flags);

[DllImport("advapi32.dll")]
public static extern void CredFree(IntPtr buffer);

[StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
public struct CREDENTIAL {
    public uint Flags;
    public uint Type;
    public string TargetName;
    public string Comment;
    public System.Runtime.InteropServices.ComTypes.FILETIME LastWritten;
    public uint CredentialBlobSize;
    public IntPtr CredentialBlob;
    public uint Persist;
    public uint AttributeCount;
    public IntPtr Attributes;
    public string TargetAlias;
    public string UserName;
}
'@
}

# Returns @{ Username = '...'; Password = '...' } (plaintext only held transiently
# in the caller's own variables -- callers should avoid Write-Host'ing .Password).
function Get-WindowsCredential {
    param([string]$Target)

    [IntPtr]$ptr = [IntPtr]::Zero
    $ok = [CredMgrNative.Native]::CredRead($Target, 1, 0, [ref]$ptr)
    if (-not $ok) {
        throw "No stored credential named '$Target'. Run save_dimaxis_credential.ps1 first."
    }
    try {
        $cred = [Runtime.InteropServices.Marshal]::PtrToStructure($ptr, [Type][CredMgrNative.Native+CREDENTIAL])
        $pwBytes = New-Object byte[] $cred.CredentialBlobSize
        [Runtime.InteropServices.Marshal]::Copy($cred.CredentialBlob, $pwBytes, 0, $cred.CredentialBlobSize)
        $password = [Text.Encoding]::Unicode.GetString($pwBytes)
        return @{ Username = $cred.UserName; Password = $password }
    } finally {
        [CredMgrNative.Native]::CredFree($ptr)
    }
}

# Stores/overwrites a generic credential. $Password is a SecureString; the
# plaintext only ever exists transiently in local variables here, zeroed/freed
# immediately after the Win32 call.
function Save-WindowsCredential {
    param([string]$Target, [string]$Username, [securestring]$Password)

    $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($Password)
    try {
        $plain = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
        $bytes = [Text.Encoding]::Unicode.GetBytes($plain)
        $blob = [Runtime.InteropServices.Marshal]::AllocHGlobal($bytes.Length)
        try {
            [Runtime.InteropServices.Marshal]::Copy($bytes, 0, $blob, $bytes.Length)
            $cred = New-Object CredMgrNative.Native+CREDENTIAL
            $cred.Type = 1          # CRED_TYPE_GENERIC
            $cred.TargetName = $Target
            $cred.CredentialBlobSize = [uint32]$bytes.Length
            $cred.CredentialBlob = $blob
            $cred.Persist = 2       # CRED_PERSIST_LOCAL_MACHINE
            $cred.UserName = $Username
            if (-not [CredMgrNative.Native]::CredWrite([ref]$cred, 0)) {
                throw "CredWrite failed: Win32 error $([Runtime.InteropServices.Marshal]::GetLastWin32Error())"
            }
        } finally {
            [Runtime.InteropServices.Marshal]::FreeHGlobal($blob)
            [Array]::Clear($bytes, 0, $bytes.Length)
        }
    } finally {
        [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    }
}
