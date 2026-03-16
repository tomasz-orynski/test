typedef struct MEMORYSTATUSEX {
    LONG dwLength;
    LONG dwMemoryLoad;
    CURRENCY ullTotalPhys;
    CURRENCY ullAvailPhys;
    CURRENCY ullTotalPageFile;
    CURRENCY ullAvailPageFile;
    CURRENCY ullTotalVirtual;
    CURRENCY ullAvailVirtual;
    CURRENCY ullAvailExtendedVirtual;
} MEMORYSTATUSEX;

typedef struct MEMORYSTATUS { 
    LONG dwLength; 
    LONG dwMemoryLoad; 
    LONG dwTotalPhys; 
    LONG dwAvailPhys; 
    LONG dwTotalPageFile; 
    LONG dwAvailPageFile; 
    LONG dwTotalVirtual; 
    LONG dwAvailVirtual; 
} MEMORYSTATUS;

/* Global Memory Flags */
typedef enum GMEM {
     GMEM_FIXED          = 0x0000,
     GMEM_MOVEABLE       = 0x0002,
     GMEM_NOCOMPACT      = 0x0010,
     GMEM_NODISCARD      = 0x0020,
     GMEM_ZEROINIT       = 0x0040,
     GMEM_MODIFY         = 0x0080,
     GMEM_DISCARDABLE    = 0x0100,
     GMEM_NOT_BANKED     = 0x1000,
     GMEM_SHARE          = 0x2000,
     GMEM_DDESHARE       = 0x2000,
     GMEM_NOTIFY         = 0x4000,
     GMEM_LOWER          = 0x1000,
     GMEM_VALID_FLAGS    = 0x7F72,
     GMEM_INVALID_HANDLE = 0x8000,
     GHND = 0x42,
     GPTR = 0x40,

     /* Flags returned by GlobalFlags (in addition to GMEM_DISCARDABLE) */
     GMEM_DISCARDED      = 0x4000,
     GMEM_LOCKCOUNT      = 0x00FF,
} GMEM;

typedef struct SYSTEM_INFO {
    short   wProcessorArchitecture;
    short   wReserved;
    long    dwPageSize;
    long    lpMinimumApplicationAddress;
    long    lpMaximumApplicationAddress;
    long    dwActiveProcessorMask;
    long    dwNumberOfProcessors;
    long    dwProcessorType;
    long    dwAllocationGranularity;
    short   wProcessorLevel;
    short   wProcessorRevision;
} SYSTEM_INFO;

typedef struct STARTUPINFO {
    DWORD   cb;
    LONG	lpReserved;
    LONG	lpDesktop;
    LONG	lpTitle;
    DWORD   dwX;
    DWORD   dwY;
    DWORD   dwXSize;
    DWORD   dwYSize;
    DWORD   dwXCountChars;
    DWORD   dwYCountChars;
    DWORD   dwFillAttribute;
    DWORD   dwFlags;
    WORD    wShowWindow;
    WORD    cbReserved2;
    LONG    lpReserved2;
    HANDLE  hStdInput;
    HANDLE  hStdOutput;
    HANDLE  hStdError;
} STARTUPINFO;

typedef struct PROCESS_INFORMATION {
    HANDLE hProcess;
    HANDLE hThread;
    DWORD dwProcessId;
    DWORD dwThreadId;
} PROCESS_INFORMATION;

[
    dllname("kernel32.dll")
]
module kernel32 {

    [entry("lstrlenW")]
    LONG lstrlenW (
        [in] LONG StringPtr);

    [entry("lstrlenA")]
    LONG lstrlenA (
        [in] LONG StringPtr);

    [entry("lstrcpyA")]
    LONG lstrcpyA (
        [in] LPSTR Dest,
        [in] LONG Src);

    [entry("GetLastError")]
	DWORD GetLastError();

    [entry("FileTimeToLocalFileTime")]
    BOOL FileTimeToLocalFileTime(
        [in] CURRENCY *lpFileTime,
        [in, out] CURRENCY *lpLocalFileTime);

    [entry("LocalFileTimeToFileTime")]
    BOOL LocalFileTimeToFileTime(
        [in] CURRENCY *lpFileTime,
        [in, out] CURRENCY *lpLocalFileTime);

    [entry("FileTimeToSystemTime")]
    BOOL FileTimeToSystemTime(
        [in] CURRENCY *lpFileTime,
        [in, out] SYSTEMTIME *lpSystemTime);

    [entry("SystemTimeToFileTime")]
    BOOL SystemTimeToFileTime(
            [in] SYSTEMTIME *lpSystemTime,
            [in, out] CURRENCY *lpFileTime);

    [entry("RtlMoveMemory")]
    void MoveMemory(
        [in] void *pDest,
        [in] void *pSource,
        [in] LONG ByteLen);

    [entry("RtlMoveMemory")]
    void MoveMemoryToLPSTR(
        [in] LPSTR pDest,
        [in] void *pSource,
        [in] LONG ByteLen);

    [entry("RtlMoveMemory")]
    void MoveMemoryFromLPSTR(
        [in] void *pDest,
        [in] LPSTR pSource,
        [in] LONG ByteLen);

    [entry("RtlCopyMemory")]
	void RtlCopyMemory (
		[in] void *Destination,
		[in] void *Source,
		[in] LONG ByteLen);

    [entry("RtlMoveMemory")]
	void RtlMoveMemory (
		[in] void *Destination,
		[in] void *Source,
		[in] LONG ByteLen);

    [entry("RtlFillMemory")]
	void RtlFillMemory (
		[in] void *Destination,
		[in] LONG ByteLen,
		[in] BYTE Fill);

    [entry("RtlZeroMemory")]
	void RtlZeroMemory (
		[in] void *Destination,
		[in] LONG ByteLen);

    /* Global memory API */

    [entry("GlobalAlloc")]
    LONG GlobalAlloc(
        [in] GMEM uFlags,
        [in] LONG dwBytes);

    [entry("GlobalReAlloc")]
    LONG GlobalReAlloc(
        [in] LONG hMem,
        [in] LONG dwBytes,
        [in] GMEM uFlags);

    [entry("GlobalSize")]
    LONG GlobalSize(
        [in] LONG hMem);

    [entry("GlobalFlags")]
    GMEM GlobalFlags(
        [in] LONG hMem);

    [entry("GlobalLock")]
    LONG GlobalLock(
        [in] LONG hMem);

    [entry("GlobalHandle")]
    LONG GlobalHandle(
        [in] LONG pMem);

    [entry("GlobalUnlock")]
    BOOL GlobalUnlock(
        [in] LONG hMem);

    [entry("GlobalFree")]
    LONG GlobalFree(
        [in] LONG hMem);

    [entry("GlobalCompact")]
    LONG GlobalCompact(
        [in] LONG dwMinFree);

    [entry("GlobalFix")]
    void GlobalFix(
        [in] LONG hMem);

    [entry("GlobalUnfix")]
    void GlobalUnfix(
        [in] LONG hMem);

    [entry("GlobalWire")]
    void GlobalWire(
        [in] LONG hMem);

    [entry("GlobalUnWire")]
    BOOL GlobalUnWire(
        [in] LONG hMem);

    [entry("GlobalMemoryStatus")]
    void GlobalMemoryStatus(
        [in, out] MEMORYSTATUS *lpBuffer);

    [entry("GlobalMemoryStatusEx")]
    BOOL GlobalMemoryStatusEx(
        [in, out] MEMORYSTATUSEX *lpBuffer);

    [entry("SetCurrentDirectoryA")]
    BOOL SetCurrentDirectoryA(
        [in] LPSTR lpPathName);

    [entry("SetCurrentDirectoryW")]
    BOOL SetCurrentDirectoryW(
        [in] LPWSTR lpPathName);

    [entry("GetCurrentDirectoryA")]
    LONG GetCurrentDirectoryA(
        [in] LONG nBufferLength,
        [in, out] LPSTR lpBuffer);

    [entry("GetCurrentDirectoryW")]
    LONG GetCurrentDirectoryW(
        [in] LONG nBufferLength,
        [in, out] LPWSTR lpBuffer);

    [entry("GetSystemInfo")]
    void GetSystemInfo(
        [in, out] SYSTEM_INFO *lpSystemInfo
    );

    [entry("ExpandEnvironmentStringsA")]
    LONG ExpandEnvironmentStringsA(
        [in] LPSTR lpSrc,
        [in, out] LPSTR lpDst,
        [in] DWORD nSize
    );

    [entry("ExpandEnvironmentStringsW")]
    LONG ExpandEnvironmentStringsW(
        [in] LPWSTR lpSrc,
        [in, out] LPWSTR lpDst,
        [in] DWORD nSize
    );

    [entry("SetEnvironmentVariableW")]
	BOOL SetEnvironmentVariableA(
		[in] LPSTR lpName,
		[in] LPSTR lpValue
    );

    [entry("SetEnvironmentVariableW")]
	BOOL SetEnvironmentVariableW(
		[in] LPWSTR lpName,
		[in] LPWSTR lpValue
    );

    [entry("GetShortPathNameA")]
    LONG GetShortPathNameA(
        [in] LPSTR lpszLongPath,
        [in, out] LPSTR lpszShortPath,
        [in] DWORD cchBuffer
        );

    [entry("GetShortPathNameW")]
    LONG GetShortPathNameW(
        [in] LPWSTR lpszLongPath,
        [in, out] LPWSTR lpszShortPath,
        [in] DWORD cchBuffer
        );

    [entry("GetLongPathNameA")]
    LONG GetLongPathNameA(
        [in] LPSTR lpszShortPath,
        [in, out] LPSTR lpszLongPath,
        [in] DWORD cchBuffer
        );

    [entry("GetLongPathNameW")]
    LONG GetLongPathNameW(
        [in] LPWSTR lpszShortPath,
        [in, out] LPWSTR lpszLongPath,
        [in] DWORD cchBuffer
        );

    [entry("WaitForSingleObject")]
    DWORD
    WaitForSingleObject(
        [in] HANDLE hHandle,
        [in] DWORD dwMilliseconds
        );

    [entry("WaitForMultipleObjects")]
    DWORD
    WaitForMultipleObjects(
        [in] DWORD nCount,
        [in] HANDLE *lpHandles,
        [in] BOOL bWaitAll,
        [in] DWORD dwMilliseconds
        );

    [entry("Sleep")]
    VOID
    Sleep(
        [in] DWORD dwMilliseconds
        );

    [entry("CloseHandle")]
    BOOL
    CloseHandle(
        [in] HANDLE hObject
        );

    [entry("CreateProcessA")]
	BOOL
	CreateProcessA(
		[in] LPSTR lpApplicationName,
		[in] LPSTR lpCommandLine,
		[in] VOID *lpProcessAttributes,
		[in] VOID *lpThreadAttributes,
		[in] BOOL bInheritHandles,
		[in] DWORD dwCreationFlags,
		[in] LONG lpEnvironment,
		[in] LPSTR lpCurrentDirectory,
		[in] STARTUPINFO *lpStartupInfo,
		[in, out] PROCESS_INFORMATION *lpProcessInformation
		);

    [entry("CreateProcessW")]
	BOOL
	CreateProcessW(
		[in] LPWSTR lpApplicationName,
		[in] LPWSTR lpCommandLine,
		[in] VOID *lpProcessAttributes,
		[in] VOID *lpThreadAttributes,
		[in] BOOL bInheritHandles,
		[in] DWORD dwCreationFlags,
		[in] LONG lpEnvironment,
		[in] LPWSTR lpCurrentDirectory,
		[in] STARTUPINFO *lpStartupInfo,
		[in, out] PROCESS_INFORMATION *lpProcessInformation
		);

    [entry("OpenProcess")]
    HANDLE
    OpenProcess(
        [in] DWORD dwDesiredAccess,
        [in] BOOL bInheritHandle,
        [in] DWORD dwProcessId
        );

    [entry("GetCurrentProcess")]
    HANDLE
    GetCurrentProcess(
        );

    [entry("GetCurrentProcessId")]
    DWORD
    GetCurrentProcessId(
        );

    [entry("ExitProcess")]
    VOID
    ExitProcess(
        [in] DWORD uExitCode
        );

    [entry("TerminateProcess")]
    BOOL
    TerminateProcess(
        [in] HANDLE hProcess,
        [in] DWORD uExitCode
        );

    [entry("GetExitCodeProcess")]
    BOOL
    GetExitCodeProcess(
        [in] HANDLE hProcess,
        [out] DWORD *lpExitCode
        );

    [entry("FatalExit")]
    VOID
    FatalExit(
        [in] DWORD ExitCode
        );

    [entry("GetEnvironmentStrings")]
    LONG //LPSTR
    GetEnvironmentStrings(
        );

    [entry("GetEnvironmentStringsW")]
    LONG //LPWSTR
    GetEnvironmentStringsW(
        );

    [entry("GetTickCount")]
    DWORD
    GetTickCount(
        );

    [entry("GetComputerNameA")]
	BOOL
	GetComputerNameA (
		[out] LPSTR lpBuffer,
		[in, out] DWORD *nSize
		);

    [entry("GetComputerNameW")]
	BOOL
	GetComputerNameW (
		[out] LPWSTR lpBuffer,
		[in, out] DWORD *nSize
		);

    [entry("OutputDebugStringA")]
	VOID
	OutputDebugStringA (
		[in] LPSTR lpBuffer
		);

    [entry("OutputDebugStringW")]
	VOID
	OutputDebugStringW (
		[in] LPWSTR lpBuffer
		);
}
