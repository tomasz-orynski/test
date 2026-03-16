[
	dllname("user32")
]
module user32 {

	[entry("RegisterClipboardFormatA")]
	LONG RegisterClipboardFormat(
		[in] LPSTR lpszFormat);

	[entry("SendMessageA")]
	LONG SendMessage(
                [in] LONG hWnd,
                [in] LONG wMsg,
                [in] LONG wParam,
                [in] void *lParam);

	[entry("SendMessageW")]
	LONG SendMessageW(
                [in] LONG hWnd,
                [in] LONG wMsg,
                [in] LONG wParam,
                [in] void *lParam);

	[entry("PostMessageA")]
	LONG PostMessage(
                [in] LONG hWnd,
                [in] LONG wMsg,
                [in] LONG wParam,
                [in] void *lParam);

	[entry("PostMessageW")]
	LONG PostMessageW(
                [in] LONG hWnd,
                [in] LONG wMsg,
                [in] LONG wParam,
                [in] void *lParam);

	[entry("FindWindowA")]
	LONG FindWindow(
                [in] LPSTR Class,
                [in] LPSTR Title);

	[entry("FindWindowW")]
	LONG FindWindowW(
                [in] LPWSTR Class,
                [in] LPWSTR Title);

	[entry("FindWindowExA")]
    LONG FindWindowEx(
                [in] LONG hWndParent,
                [in] LONG hWndChildAfter,
                [in] LPSTR Class,
                [in] LPSTR Title);

	[entry("FindWindowExW")]
    LONG FindWindowExW(
                [in] LONG hWndParent,
                [in] LONG hWndChildAfter,
                [in] LPWSTR Class,
                [in] LPWSTR Title);

	[entry("ShowWindow")]
    BOOL ShowWindow(
                [in] LONG hWnd,
                [in] INT nCmdShow);

	[entry("GetAsyncKeyState")]
	SHORT GetAsyncKeyState(
                [in] INT vKey);

	[entry("GetKeyState")]
	SHORT GetKeyState(
                [in] INT vKey);

	[entry("SetTimer")]
    LONG SetTimer(
                [in] LONG hWnd,
                [in] LONG nIDEvent,
                [in] LONG uElapse,
                [in] LONG lpTimerFunc);

	[entry("KillTimer")]
    LONG KillTimer(
                [in] LONG hWnd,
                [in] LONG uIDEvent);

	[entry("GetClientRect")]
    BOOL GetClientRect(
        [in] LONG hWnd,
        [out] RECT *lpRect);

	[entry("GetWindowRect")]
    BOOL GetWindowRect(
        [in] LONG hWnd,
        [out] RECT *lpRect);

	[entry("IsWindowVisible")]
    BOOL IsWindowVisible(
        [in] LONG hWnd);

	[entry("IsIconic")]
    BOOL IsIconic(
        [in] LONG hWnd);

	[entry("AnyPopup")]
    BOOL AnyPopup();

	[entry("BringWindowToTop")]
    BOOL BringWindowToTop(
        [in] LONG hWnd);

	[entry("IsZoomed")]
    BOOL IsZoomed(
        [in] LONG hWnd);

	[entry("MessageBeep")]
	BOOL
	MessageBeep(
		[in] INT uType);

	[entry("FlashWindow")]
	BOOL
	FlashWindow(
		[in] LONG hWnd,
		[in] BOOL bInvert);
}
