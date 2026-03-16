typedef struct tagINITCOMMONCONTROLSEX {
	LONG dwSize;             // size of this structure
	LONG dwICC;              // flags indicating which classes to be initialized
} INITCOMMONCONTROLSEX_;

typedef enum ICC {
	ICC_LISTVIEW_CLASSES   =0x00000001, // listview, header
	ICC_TREEVIEW_CLASSES   =0x00000002, // treeview, tooltips
	ICC_BAR_CLASSES        =0x00000004, // toolbar, statusbar, trackbar, tooltips
	ICC_TAB_CLASSES        =0x00000008, // tab, tooltips
	ICC_UPDOWN_CLASS       =0x00000010, // updown
	ICC_PROGRESS_CLASS     =0x00000020, // progress
	ICC_HOTKEY_CLASS       =0x00000040, // hotkey
	ICC_ANIMATE_CLASS      =0x00000080, // animate
	ICC_WIN95_CLASSES      =0x000000FF,
	ICC_DATE_CLASSES       =0x00000100, // month picker, date picker, time picker, updown
	ICC_USEREX_CLASSES     =0x00000200, // comboex
	ICC_COOL_CLASSES       =0x00000400, // rebar (coolbar) control
	ICC_INTERNET_CLASSES   =0x00000800,
	ICC_PAGESCROLLER_CLASS =0x00001000, // page scroller
	ICC_NATIVEFNTCTL_CLASS =0x00002000, // native font control
	ICC_STANDARD_CLASSES   =0x00004000,
	ICC_LINK_CLASS         =0x00008000,
} ICC;

typedef struct PROPSHEETPAGE {
    LONG dwSize;
    PSP_FLAGS dwFlags;
    LONG hInstance;
    LONG pResource;
    LONG hIcon;
    LONG pszTitle;
    LONG pfnDlgProc;
    LONG lParam;
    LONG pfnCallback;
    LONG pcRefParent;
} PROPSHEETPAGE;

[
    dllname("comctl32.dll")
]
module comctl32 {
    [entry("InitCommonControls")]
	void InitCommonControls		();

    [entry("InitCommonControlsEx")]
	BOOL InitCommonControlsEx	([in] INITCOMMONCONTROLSEX_ *lpICC);

    const LONG MK_ALT = 0x0020;
    const LONG DD_DEFSCROLLINSET = 11;
    const LONG DD_DEFSCROLLDELAY = 50;
    const LONG DD_DEFSCROLLINTERVAL = 50;
    const LONG DD_DEFDRAGDELAY = 200;
    const LONG DD_DEFDRAGMINDIST = 2;

    [entry("CreatePropertySheetPageA")]
    LONG CreatePropertySheetPage(
        [in] PROPSHEETPAGE *PSP);

    [entry("CreatePropertySheetPageW")]
    LONG CreatePropertySheetPageW(
        [in] PROPSHEETPAGE *PSP);

    [entry("DestroyPropertySheetPage")]
    LONG DestroyPropertySheetPage(
        [in] LONG hPage);
}
