[
    dllname("advapi32.dll")
]
module advapi32 {

    [entry("RegOpenKeyA")]
    LONG
    RegOpenKeyA (
        [in] LONG hKey,
        [in] LPSTR lpSubKey,
        [out] LONG *phkResult
        );

    [entry("RegOpenKeyW")]
    LONG
    RegOpenKeyW (
        [in] LONG hKey,
        [in] LPWSTR lpSubKey,
        [out] LONG *phkResult
        );

    [entry("RegOpenKeyExA")]
    LONG RegOpenKeyExA (
        [in] LONG hKey,
        [in] LPSTR lpSubKey,
        [in] DWORD ulOptions,
        [in] REGSAM samDesired,
        [in] LONG *phkResult
        );

    [entry("RegOpenKeyExW")]
    LONG RegOpenKeyExW (
        [in] LONG hKey,
        [in] LPWSTR lpSubKey,
        [in] DWORD ulOptions,
        [in] REGSAM samDesired,
        [in] LONG *phkResult
        );

    [entry("RegQueryValueA")]
    LONG RegQueryValueA (
        [in] LONG hKey,
        [in] LPSTR lpSubKey,
        [out] LPSTR lpValue,
        [in] void *lpcbValue
        );

    [entry("RegQueryValueW")]
    LONG RegQueryValueW (
        [in] LONG hKey,
        [in] LPWSTR lpSubKey,
        [out] LPWSTR lpValue,
        [in] LONG *lpcbValue
        );

    [entry("RegQueryValueExA")]
    LONG RegQueryValueExA (
        [in] LONG hKey,
        [in] LPSTR lpValueName,
        [in] LONG lpReserved,
        [in] LONG *lpType,
        [in] void *lpData,
        [in] LONG *lpcbData
        );

    [entry("RegQueryValueExW")]
    LONG RegQueryValueExW (
        [in] LONG hKey,
        [in] LPWSTR lpValueName,
        [in] LONG lpReserved,
        [in] LONG *lpType,
        [in] void *lpData,
        [in] LONG *lpcbData
        );

    [entry("RegEnumKeyA")]
    LONG
    RegEnumKeyA (
        [in] LONG hKey,
        [in] DWORD dwIndex,
        [out] LPSTR lpName,
        [in] DWORD cbName
        );

    [entry("RegEnumKeyW")]
    LONG
    RegEnumKeyW (
        [in] LONG hKey,
        [in] DWORD dwIndex,
        [out] LPWSTR lpName,
        [in] DWORD cbName
        );

    [entry("RegCloseKey")]
    LONG RegCloseKey (
        [in] LONG hKey
        );

    [entry("RegDeleteKeyA")]
    LONG
    RegDeleteKeyA (
        [in] LONG hKey,
        [in] LPSTR lpSubKey
        );

    [entry("RegDeleteKeyW")]
    LONG
    RegDeleteKeyW (
        [in] LONG hKey,
        [in] LPWSTR lpSubKey
        );
}
