[
    dllname("oleaut32.dll")
]
module oleaut32 {

    [entry("SystemTimeToVariantTime")]
    LONG SystemTimeToVariantTime(
        [in] SYSTEMTIME *lpSystemTime,
        [out] DOUBLE *pvtime);

    [entry("VariantTimeToSystemTime")]
    LONG VariantTimeToSystemTime(
        [in] DOUBLE vtime,
        [in] SYSTEMTIME *lpSystemTime);

    [entry("DosDateTimeToVariantTime")]
    LONG DosDateTimeToVariantTime(
        [in] short wDosDate,
        [in] short wDosTime,
        [out] DOUBLE *pvtime);

    [entry("VariantTimeToDosDateTime")]
    LONG VariantTimeToDosDateTime(
        [in] DOUBLE vtime,
        [out] short *pwDosDate,
        [out] short *pwDosTime);

    [entry("LHashValOfName")]
    LONG LHashValOfName(
        [in] LONG lcid,
        [in, string] LPWSTR szName);

    [entry("LHashValOfNameSys")]
    LONG LHashValOfNameSys(
        [in] SYSKIND syskind,
        [in] LONG  lcid,
        [in, string] LPWSTR szName);

    [entry("RegisterTypeLib")]
    HRESULT RegisterTypeLib(
        [in] ITypeLib * ptlib,
        [in] LPWSTR szFullPath,
        [in] LPWSTR szHelpDir);

    [entry("UnRegisterTypeLib")]
    HRESULT UnRegisterTypeLib(
        [in] UUID *libID,
        [in] short wVerMajor,
        [in] short wVerMinor,
        [in] LONG lcid,
        [in] SYSKIND syskind);

    [entry("CreateTypeLib")]
    HRESULT CreateTypeLib(
        [in] SYSKIND syskind,
        [in] LPWSTR *szFile,
        [out, retval] ICreateTypeLib **ppctlib);

    [entry("CreateTypeLib2")]
    HRESULT CreateTypeLib2(
        [in] SYSKIND syskind,
        [in] LPWSTR szFile,
        [out, retval] ICreateTypeLib2 **ppctlib);

    [entry("LoadRegTypeLib")]
    HRESULT LoadRegTypeLib(
        [in] UUID *rguid,
        [in] short wVerMajor,
        [in] short wVerMinor,
        [in] LONG lcid,
        [out, retval] ITypeLib ** pptlib);

    [entry("LoadTypeLibEx")]
    HRESULT LoadTypeLibEx(
        [in, string] LPWSTR szFile,
        [in] REGKIND regkind,
        [out, retval] ITypeLib **pptlib);

    [entry("LoadTypeLib")]
    HRESULT LoadTypeLib(
        [in, string] LPWSTR szFile,
        [out, retval] ITypeLib **pptlib);

    [entry("QueryPathOfRegTypeLib")]
    HRESULT QueryPathOfRegTypeLib(
        [in] UUID *GUID,
        [in] short wVerMajor,
        [in] short wVerMinor,
        [in] LONG LCID,
        [out, retval] BSTR *lpbstrPathName);

    [entry("SysAllocString")]
    BSTR SysAllocString(
        [in] LONG pStr);

    [entry("SysAllocString")]
    LONG SysAllocStringPtrPtr(
        [in] LONG pStr);

    [entry("SysAllocString")]
    LONG SysAllocStringPtr(
        [in] LPWSTR pStr);

    [entry("SysAllocString"),helpstring("This is an alias for SysAllocString")]
    BSTR RTrimNull(
        [in] LPWSTR pStr);

    [entry("SysReAllocString")]
    LONG SysReAllocString(
        [in] BSTR *in,
        [in] LONG pStr);

    [entry("SysAllocStringLen")]
    BSTR SysAllocStringLen(
        [in] LONG pStr,
        [in] LONG cb);

    [entry("SysReAllocStringLen")]
    LONG SysReAllocStringLen(
        [in] BSTR *bstr,
        [in] LONG pStr,
        [in] lONG cb);

    [entry("SysFreeString")]
    void SysFreeString(
        [in] BSTR *bstr);
 
    [entry("SysStringLen")]
    LONG SysStringLen(
        [in] BSTR str);

    [entry("SysStringByteLen")]
    LONG SysStringByteLen(
        [in] BSTR bstr);

    [entry("SysAllocStringByteLen")]
    BSTR SysAllocStringByteLen(
        [in] void *psz,
        [in] LONG len);

    [entry("VarR8Round")]
    HRESULT VarR8Round(
        [in] double dblIn,
        [in] int cDecimals,
        [out, retval] double *pdblResult);

    [entry("GetAltMonthNames")]
    HRESULT GetAltMonthNames(
        [in] LONG lcid,
        [out] LONG *prgp);

    [entry("VarFormat")]
    HRESULT VarFormat(
        [in] VARIANT *pvarIn,
        [in] LPWSTR pstrFormat,
        [in, defaultvalue(0)] LONG iFirstDay,
        [in, defaultvalue(0)] LONG iFirstWeek,
        [in, defaultvalue(0)] VARFORMAT_FLAGS dwFlags,
        [out, retval] BSTR *pbstrOut);

    [entry("VarFormatDateTime")]
    HRESULT VarFormatDateTime(
        [in] VARIANT *pvarIn,
        [in, defaultvalue(0)] NAMEDFORMATS iNamedFormat,
        [in, defaultvalue(0)] VARFORMAT_FLAGS dwFlags,
        [out, retval] BSTR *pbstrOut);

    [entry("VarFormatNumber")]
    HRESULT VarFormatNumber(
        [in] VARIANT *pvarIn,
        [in, defaultvalue(-1)] LONG iNumDig,
        [in, defaultvalue(-2)] LONG iIncLead,
        [in, defaultvalue(-2)] LONG iUseParens,
        [in, defaultvalue(-2)] LONG iGroup,
        [in, defaultvalue(0)] VARFORMAT_FLAGS dwFlags,
        [out, retval] BSTR *pbstrOut);

    [entry("VarFormatPercent")]
    HRESULT VarFormatPercent(
        [in] VARIANT *pvarIn,
        [in, defaultvalue(-1)] LONG iNumDig,
        [in, defaultvalue(-2)] LONG iIncLead,
        [in, defaultvalue(-2)] LONG iUseParens,
        [in, defaultvalue(-2)] LONG iGroup,
        [in, defaultvalue(0)] VARFORMAT_FLAGS dwFlags,
        [out, retval] BSTR *pbstrOut);

    [entry("VarFormatCurrency")]
    HRESULT VarFormatCurrency(
        [in] VARIANT *pvarIn,
        [in, defaultvalue(-1)] LONG iNumDig,
        [in, defaultvalue(-2)] LONG iIncLead,
        [in, defaultvalue(-2)] LONG iUseParens,
        [in, defaultvalue(-2)] LONG iGroup,
        [in, defaultvalue(0)] VARFORMAT_FLAGS dwFlags,
        [out, retval] BSTR *pbstrOut);

    [entry("VarWeekdayName")]
    HRESULT VarWeekdayName(
        [in] LONG iWeekday,
        [in, defaultvalue(0)] BOOL fAbbrev,
        [in, defaultvalue(0)] LONG iFirstDay,
        [in, defaultvalue(0)] VARFORMAT_FLAGS dwFlags,
        [out, retval] BSTR *pbstrOut);

    [entry("VarMonthName")]
    HRESULT VarMonthName(
        [in] LONG iMonth, 
        [in, defaultvalue(0)] BOOL fAbbrev,
        [in, defaultvalue(0)] VARFORMAT_FLAGS dwFlags,
        [out, retval] BSTR *pbstrOut);

    [entry("VarFormatFromTokens")]
    HRESULT VarFormatFromTokens(
        [in] VARIANT *pvarIn,
        [in] LPWSTR pstrFormat,
        [in] void *pbTokCur,
        [in] VARFORMAT_FLAGS dwFlags,
        [out] BSTR *pbstrOut, 
        [in] LONG lcid);

    [entry("VarTokenizeFormatString")]
    HRESULT VarTokenizeFormatString(
        [in] LPWSTR pstrFormat,
        [in] void *rgbTok,
        [in] LONG cbTok,
        [in, defaultvalue(0)] LONG iFirstDay,
        [in, defaultvalue(0)] LONG iFirstWeek,
        [in, defaultvalue(0)] LONG lcid,
        [in, defaultvalue(0)] LONG *pcbActual);

    [entry("DispGetParam")]
    HRESULT DispGetParam(
        [in] DISPPARAMS *pdispparams,
        [in] LONG position,
        [in] short vtTarg,
        [out] VARIANT *pvarResult,
        [out] LONG *puArgErr);

    [entry("DispGetIDsOfNames")]
    HRESULT DispGetIDsOfNames(
        [in] ITypeInfo * ptinfo,
        [in] LPWSTR *rgszNames,
        [in] LONG cNames,
        [out] LONG *rgdispid);

    [entry("DispInvoke")]
    HRESULT DispInvoke(
        [in] void *this,
        [in] ITypeInfo *ptinfo,
        [in] LONG dispidMember,
        [in] short wFlags,
        [in, out] DISPPARAMS *pparams,
        [out] VARIANT *pvarResult,
        [in, out] EXCEPINFO *pexcepinfo,
        [out] LONG *puArgErr);

    [entry("CreateStdDispatch")]
    HRESULT CreateStdDispatch(
        [in] stdole.IUnknown*punkOuter,
        [in] void *pvThis,
        [in] ITypeInfo *ptinfo,
        [out, retval] stdole.IUnknown **ppunkStdDisp);

    [entry("RegisterActiveObject")]
    HRESULT RegisterActiveObject(
        [in] stdole.IUnknown *punk,
        [in] UUID *rclsid,
        [in, defaultvalue(0)] ACTIVEOBJECTFLAGS dwFlags,
        [out, retval] LONG *pdwRegister);

    [entry("RevokeActiveObject")]
    HRESULT RevokeActiveObject(
        [in] LONG dwRegister,
        [in, defaultvalue(0)] LONG pvReserved);

    [entry("GetActiveObject")]
    HRESULT GetActiveObject(
        [in] UUID *rclsid,
        [in, defaultvalue(0)] LONG pvReserved,
        [out, retval] stdole.IUnknown **ppunk);

    [entry("SetErrorInfo")]
    HRESULT SetErrorInfo(
        [in] LONG dwReserved,
        [in] IErrorInfo *perrinfo);

    [entry("GetErrorInfo")]
    HRESULT GetErrorInfo(
        [in, defaultvalue(0)] LONG dwReserved,
        [out, retval] IErrorInfo **pperrinfo);

    [entry("CreateErrorInfo")]
    HRESULT CreateErrorInfo(
        [out, retval] ICreateErrorInfo **pperrinfo);

    [entry("GetRecordInfoFromTypeInfo")]
    HRESULT GetRecordInfoFromTypeInfo(
        [in] ITypeInfo *pTypeInfo,
        [out, retval] IRecordInfo **ppRecInfo);

    [entry("GetRecordInfoFromGuids")]
    HRESULT GetRecordInfoFromGuids(
        [in] UUID *rGuidTypeLib,
        [in] LONG uVerMajor,
        [in] LONG uVerMinor,
        [in] LONG lcid,
        [in] UUID *rGuidTypeInfo,
        [out, retval] IRecordInfo **ppRecInfo);

    [entry("VarParseNumFromStr")]
    HRESULT VarParseNumFromStr(
        [in] LPWSTR strIn,
        [in] LONG lcid,
        [in] NUMPRS dwFlags,
        [in] NUMPARSE *pnumprs,
        [in] BYTE *rgbDig);

    [entry("VarNumFromParseNum")]
    HRESULT VarNumFromParseNum(
        [in] NUMPARSE *pnumprs,
        [in] BYTE *rgbDig,
        [in] LONG dwVtBits,
        [out, retval] VARIANT *pvar);

    [entry("VarBstrCat")]
    HRESULT VarBstrCat( 
        [in] BSTR bstrLeft,         
        [in] BSTR bstrRight,  
        [out, retval] BSTR *pbstrResult);

    [entry("VarBstrCmp")]
    VARCMP VarBstrCmp( 
        [in] BSTR bstrLeft,         
        [in] BSTR bstrRight,  
        [in] LONG lcid,
        [in] NORM dwFlags);

    [entry("VariantChangeType")]
    HRESULT VariantChangeType( 
        [in] VARIANT *pvargDest,  
        [in] VARIANT *pvarSrc,  
        [in] short wFlags,  
        [in] short vt);

    [entry("VariantChangeTypeEx")]
    HRESULT VariantChangeTypeEx( 
        [in] VARIANT *pvargDest,  
        [in] VARIANT *pvarSrc,  
        [in] LONG lcid,             
        [in] short wFlags,  
        [in] short vt);
        
    [entry("VariantClear")]
    HRESULT VariantClear( 
        [in] VARIANT *pvarg);

    [entry("VariantCopy")]
    HRESULT VariantCopy( 
        [in, out] VARIANT *pvargDest,
        [in] VARIANT *pvargSrc);

    [entry("VariantCopy")]
    HRESULT VariantCopyPtrVar( 
        [in] LONG pvargDest,
        [in] VARIANT *pvargSrc);

    [entry("VariantCopy")]
    HRESULT VariantCopyVarPtr( 
        [in, out] VARIANT *pvargDest,
        [in] LONG pvargSrc);

    [entry("VariantCopy")]
    HRESULT VariantCopyPtr( 
        [in] LONG pvargDest,
        [in] LONG pvargSrc);

    [entry("VariantCopyInd")]
    HRESULT VariantCopyInd( 
        [in, out] VARIANT *pvargDest,
        [in] VARIANT *pvargSrc);

    [entry("VariantCopyInd")]
    HRESULT VariantCopyIndPtrVar( 
        [in] LONG pvargDest,
        [in] VARIANT *pvargSrc);

    [entry("VariantCopyInd")]
    HRESULT VariantCopyIndVarPtr( 
        [in, out] VARIANT *pvargDest,
        [in] LONG pvargSrc);

    [entry("VariantCopyInd")]
    HRESULT VariantCopyIndPtr( 
        [in] LONG pvargDest,
        [in] LONG pvargSrc);

    [entry("VariantInit")]
    void VariantInit(
        [in] VARIANT *pvarg);




/*
	[entry("VarUI1FromI2")]
	HRESULT VarUI1FromI2(
		[in] SHORT sIn,
		[out] BYTE * pbOut);

	[entry("VarUI1FromI4")]
	HRESULT VarUI1FromI4(
		[in] LONG lIn,
		[out] BYTE * pbOut);

	[entry("VarUI1FromR4")]
	HRESULT VarUI1FromR4(
		[in] FLOAT fltIn,
		[out] BYTE * pbOut);

	[entry("VarUI1FromR8")]
	HRESULT VarUI1FromR8(
		[in] DOUBLE dblIn,
		[out] BYTE * pbOut);

	[entry("VarUI1FromCy")]
	HRESULT VarUI1FromCy(
		[in] CURRENCY cyIn,
		[out] BYTE * pbOut);

	[entry("VarUI1FromDate")]
	HRESULT VarUI1FromDate(
		[in] DATE dateIn,
		[out] BYTE * pbOut);

	[entry("VarUI1FromStr")]
	HRESULT VarUI1FromStr(
		[in] BSTR strIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] BYTE * pbOut);

	[entry("VarUI1FromDisp")]
	HRESULT VarUI1FromDisp(
		[in] IDispatch * pdispIn,
		[in] LONG lcid,
		[out] BYTE * pbOut);

	[entry("VarUI1FromBool")]
	HRESULT VarUI1FromBool(
		[in] VARIANT_BOOL boolIn,
		[out] BYTE * pbOut);

	[entry("VarUI1FromI1")]
	HRESULT VarUI1FromI1(
		[in] CHAR cIn,
		[out] BYTE *pbOut);

	[entry("VarUI1FromUI2")]
	HRESULT VarUI1FromUI2(
		[in] USHORT uiIn,
		[out] BYTE *pbOut);

	[entry("VarUI1FromUI4")]
	HRESULT VarUI1FromUI4(
		[in] ULONG ulIn,
		[out] BYTE *pbOut);

	[entry("VarUI1FromDec")]
	HRESULT VarUI1FromDec(
		[in] DECIMAL *pdecIn,
		[out] BYTE *pbOut);
*/

/*
	[entry("VarI2FromUI1")]
	HRESULT VarI2FromUI1(
		[in] BYTE bIn,
		[out] SHORT * psOut);
*/
	[entry("VarI2FromI4")]
	HRESULT VarI2FromI4(
		[in] LONG lIn,
		[out] SHORT * psOut);

	[entry("VarI2FromR4")]
	HRESULT VarI2FromR4(
		[in] FLOAT fltIn,
		[out] SHORT * psOut);

	[entry("VarI2FromR8")]
	HRESULT VarI2FromR8(
		[in] DOUBLE dblIn,
		[out] SHORT * psOut);

	[entry("VarI2FromCy")]
	HRESULT VarI2FromCy(
		[in] CURRENCY cyIn,
		[out] SHORT * psOut);

	[entry("VarI2FromDate")]
	HRESULT VarI2FromDate(
		[in] DATE dateIn,
		[out] SHORT * psOut);

	[entry("VarI2FromStr")]
	HRESULT VarI2FromStr(
		[in] BSTR strIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] SHORT * psOut);

	[entry("VarI2FromDisp")]
	HRESULT VarI2FromDisp(
		[in] IDispatch * pdispIn,
		[in] LONG lcid,
		[out] SHORT * psOut);

	[entry("VarI2FromBool")]
	HRESULT VarI2FromBool(
		[in] VARIANT_BOOL boolIn,
		[out] SHORT * psOut);

	[entry("VarI2FromI1")]
	HRESULT VarI2FromI1(
		[in] CHAR cIn,
		[out] SHORT *psOut);
/*
	[entry("VarI2FromUI2")]
	HRESULT VarI2FromUI2(
		[in] USHORT uiIn,
		[out] SHORT *psOut);

	[entry("VarI2FromUI4")]
	HRESULT VarI2FromUI4(
		[in] ULONG ulIn,
		[out] SHORT *psOut);
*/
	[entry("VarI2FromDec")]
	HRESULT VarI2FromDec(
		[in] DECIMAL *pdecIn,
		[out] SHORT *psOut);

/*
	[entry("VarI4FromUI1")]
	HRESULT VarI4FromUI1(
		[in] BYTE bIn,
		[out] LONG * plOut);
*/
	[entry("VarI4FromI2")]
	HRESULT VarI4FromI2(
		[in] SHORT sIn,
		[out] LONG * plOut);

	[entry("VarI4FromR4")]
	HRESULT VarI4FromR4(
		[in] FLOAT fltIn,
		[out] LONG * plOut);

	[entry("VarI4FromR8")]
	HRESULT VarI4FromR8(
		[in] DOUBLE dblIn,
		[out] LONG * plOut);

	[entry("VarI4FromCy")]
	HRESULT VarI4FromCy(
		[in] CURRENCY cyIn,
		[out] LONG * plOut);

	[entry("VarI4FromDate")]
	HRESULT VarI4FromDate(
		[in] DATE dateIn,
		[out] LONG * plOut);

	[entry("VarI4FromStr")]
	HRESULT VarI4FromStr(
		[in] BSTR strIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] LONG * plOut);

	[entry("VarI4FromDisp")]
	HRESULT VarI4FromDisp(
		[in] IDispatch * pdispIn,
		[in] LONG lcid,
		[out] LONG * plOut);

	[entry("VarI4FromBool")]
	HRESULT VarI4FromBool(
		[in] VARIANT_BOOL boolIn,
		[out] LONG * plOut);

	[entry("VarI4FromI1")]
	HRESULT VarI4FromI1(
		[in] CHAR cIn,
		[out] LONG *plOut);
/*
	[entry("VarI4FromUI2")]
	HRESULT VarI4FromUI2(
		[in] USHORT uiIn,
		[out] LONG *plOut);

	[entry("VarI4FromUI4")]
	HRESULT VarI4FromUI4(
		[in] ULONG ulIn,
		[out] LONG *plOut);
*/
	[entry("VarI4FromDec")]
	HRESULT VarI4FromDec(
		[in] DECIMAL *pdecIn,
		[out] LONG *plOut);

	[entry("VarI4FromInt")]
	HRESULT VarI4FromInt(
		[in] INT intIn,
		[out] LONG *plOut);

/*
	[entry("VarR4FromUI1")]
	HRESULT VarR4FromUI1(
		[in] BYTE bIn,
		[out] FLOAT * pfltOut);
*/
	[entry("VarR4FromI2")]
	HRESULT VarR4FromI2(
		[in] SHORT sIn,
		[out] FLOAT * pfltOut);

	[entry("VarR4FromI4")]
	HRESULT VarR4FromI4(
		[in] LONG lIn,
		[out] FLOAT * pfltOut);

	[entry("VarR4FromR8")]
	HRESULT VarR4FromR8(
		[in] DOUBLE dblIn,
		[out] FLOAT * pfltOut);

	[entry("VarR4FromCy")]
	HRESULT VarR4FromCy(
		[in] CURRENCY cyIn,
		[out] FLOAT * pfltOut);

	[entry("VarR4FromDate")]
	HRESULT VarR4FromDate(
		[in] DATE dateIn,
		[out] FLOAT * pfltOut);

	[entry("VarR4FromStr")]
	HRESULT VarR4FromStr(
		[in] BSTR strIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] FLOAT *pfltOut);

	[entry("VarR4FromDisp")]
	HRESULT VarR4FromDisp(
		[in] IDispatch * pdispIn,
		[in] LONG lcid,
		[out] FLOAT * pfltOut);

	[entry("VarR4FromBool")]
	HRESULT VarR4FromBool(
		[in] VARIANT_BOOL boolIn,
		[out] FLOAT * pfltOut);

	[entry("VarR4FromI1")]
	HRESULT VarR4FromI1(
		[in] CHAR cIn,
		[out] FLOAT *pfltOut);
/*
	[entry("VarR4FromUI2")]
	HRESULT VarR4FromUI2(
		[in] USHORT uiIn,
		[out] FLOAT *pfltOut);

	[entry("VarR4FromUI4")]
	HRESULT VarR4FromUI4(
		[in] ULONG ulIn,
		[out] FLOAT *pfltOut);
*/
	[entry("VarR4FromDec")]
	HRESULT VarR4FromDec(
		[in] DECIMAL *pdecIn,
		[out] FLOAT *pfltOut);

/*
	[entry("VarR8FromUI1")]
	HRESULT VarR8FromUI1(
		[in] BYTE bIn,
		[out] DOUBLE * pdblOut);
*/
	[entry("VarR8FromI2")]
	HRESULT VarR8FromI2(
		[in] SHORT sIn,
		[out] DOUBLE * pdblOut);

	[entry("VarR8FromI4")]
	HRESULT VarR8FromI4(
		[in] LONG lIn,
		[out] DOUBLE * pdblOut);

	[entry("VarR8FromR4")]
	HRESULT VarR8FromR4(
		[in] FLOAT fltIn,
		[out] DOUBLE * pdblOut);

	[entry("VarR8FromCy")]
	HRESULT VarR8FromCy(
		[in] CURRENCY cyIn,
		[out] DOUBLE * pdblOut);

	[entry("VarR8FromDate")]
	HRESULT VarR8FromDate(
		[in] DATE dateIn,
		[out] DOUBLE * pdblOut);

	[entry("VarR8FromStr")]
	HRESULT VarR8FromStr(
		[in] BSTR strIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] DOUBLE *pdblOut);

	[entry("VarR8FromDisp")]
	HRESULT VarR8FromDisp(
		[in] IDispatch * pdispIn,
		[in] LONG lcid,
		[out] DOUBLE * pdblOut);

	[entry("VarR8FromBool")]
	HRESULT VarR8FromBool(
		[in] VARIANT_BOOL boolIn,
		[out] DOUBLE * pdblOut);

	[entry("VarR8FromI1")]
	HRESULT VarR8FromI1(
		[in] CHAR cIn,
		[out] DOUBLE *pdblOut);
/*
	[entry("VarR8FromUI2")]
	HRESULT VarR8FromUI2(
		[in] USHORT uiIn,
		[out] DOUBLE *pdblOut);

	[entry("VarR8FromUI4")]
	HRESULT VarR8FromUI4(
		[in] ULONG ulIn,
		[out] DOUBLE *pdblOut);
*/
	[entry("VarR8FromDec")]
	HRESULT VarR8FromDec(
		[in] DECIMAL *pdecIn,
		[out] DOUBLE *pdblOut);

/*
	[entry("VarDateFromUI1")]
	HRESULT VarDateFromUI1(
		[in] BYTE bIn,
		[out] DATE * pdateOut);
*/
	[entry("VarDateFromI2")]
	HRESULT VarDateFromI2(
		[in] SHORT sIn,
		[out] DATE * pdateOut);

	[entry("VarDateFromI4")]
	HRESULT VarDateFromI4(
		[in] LONG lIn,
		[out] DATE * pdateOut);

	[entry("VarDateFromR4")]
	HRESULT VarDateFromR4(
		[in] FLOAT fltIn,
		[out] DATE * pdateOut);

	[entry("VarDateFromR8")]
	HRESULT VarDateFromR8(
		[in] DOUBLE dblIn,
		[out] DATE * pdateOut);

	[entry("VarDateFromCy")]
	HRESULT VarDateFromCy(
		[in] CURRENCY cyIn,
		[out] DATE * pdateOut);

	[entry("VarDateFromStr")]
	HRESULT VarDateFromStr(
		[in] BSTR strIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] DATE *pdateOut);

	[entry("VarDateFromDisp")]
	HRESULT VarDateFromDisp(
		[in] IDispatch * pdispIn,
		[in] LONG lcid,
		[out] DATE * pdateOut);

	[entry("VarDateFromBool")]
	HRESULT VarDateFromBool(
		[in] VARIANT_BOOL boolIn,
		[out] DATE * pdateOut);

	[entry("VarDateFromI1")]
	HRESULT VarDateFromI1(
		[in] CHAR cIn,
		[out] DATE *pdateOut);
/*
	[entry("VarDateFromUI2")]
	HRESULT VarDateFromUI2(
		[in] USHORT uiIn,
		[out] DATE *pdateOut);

	[entry("VarDateFromUI4")]
	HRESULT VarDateFromUI4(
		[in] ULONG ulIn,
		[out] DATE *pdateOut);
*/
	[entry("VarDateFromDec")]
	HRESULT VarDateFromDec(
		[in] DECIMAL *pdecIn,
		[out] DATE *pdateOut);

/*
	[entry("VarCyFromUI1")]
	HRESULT VarCyFromUI1(
		[in] BYTE bIn,
		[out] CURRENCY * pcyOut);
*/
	[entry("VarCyFromI2")]
	HRESULT VarCyFromI2(
		[in] SHORT sIn,
		[out] CURRENCY * pcyOut);

	[entry("VarCyFromI4")]
	HRESULT VarCyFromI4(
		[in] LONG lIn,
		[out] CURRENCY * pcyOut);

	[entry("VarCyFromR4")]
	HRESULT VarCyFromR4(
		[in] FLOAT fltIn,
		[out] CURRENCY * pcyOut);

	[entry("VarCyFromR8")]
	HRESULT VarCyFromR8(
		[in] DOUBLE dblIn,
		[out] CURRENCY * pcyOut);

	[entry("VarCyFromDate")]
	HRESULT VarCyFromDate(
		[in] DATE dateIn,
		[out] CURRENCY * pcyOut);

	[entry("VarCyFromStr")]
	HRESULT VarCyFromStr(
		[in] BSTR strIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] CURRENCY * pcyOut);

	[entry("VarCyFromDisp")]
	HRESULT VarCyFromDisp(
		[in] IDispatch * pdispIn,
		[in] LONG lcid,
		[out] CURRENCY * pcyOut);

	[entry("VarCyFromBool")]
	HRESULT VarCyFromBool(
		[in] VARIANT_BOOL boolIn,
		[out] CURRENCY * pcyOut);

	[entry("VarCyFromI1")]
	HRESULT VarCyFromI1(
		[in] CHAR cIn,
		[out] CURRENCY *pcyOut);
/*
	[entry("VarCyFromUI2")]
	HRESULT VarCyFromUI2(
		[in] USHORT uiIn,
		[out] CURRENCY *pcyOut);

	[entry("VarCyFromUI4")]
	HRESULT VarCyFromUI4(
		[in] ULONG ulIn,
		[out] CURRENCY *pcyOut);
*/
	[entry("VarCyFromDec")]
	HRESULT VarCyFromDec(
		[in] DECIMAL *pdecIn,
		[out] CURRENCY *pcyOut);

/*
	[entry("VarBstrFromUI1")]
	HRESULT VarBstrFromUI1(
		[in] BYTE bVal,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] BSTR * pbstrOut);
*/
	[entry("VarBstrFromI2")]
	HRESULT VarBstrFromI2(
		[in] SHORT iVal,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] BSTR * pbstrOut);

	[entry("VarBstrFromI4")]
	HRESULT VarBstrFromI4(
		[in] LONG lIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] BSTR * pbstrOut);

	[entry("VarBstrFromR4")]
	HRESULT VarBstrFromR4(
		[in] FLOAT fltIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] BSTR * pbstrOut);

	[entry("VarBstrFromR8")]
	HRESULT VarBstrFromR8(
		[in] DOUBLE dblIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] BSTR * pbstrOut);

	[entry("VarBstrFromCy")]
	HRESULT VarBstrFromCy(
		[in] CURRENCY cyIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] BSTR * pbstrOut);

	[entry("VarBstrFromDate")]
	HRESULT VarBstrFromDate(
		[in] DATE dateIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] BSTR * pbstrOut);

	[entry("VarBstrFromDisp")]
	HRESULT VarBstrFromDisp(
		[in] IDispatch * pdispIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] BSTR * pbstrOut);

	[entry("VarBstrFromBool")]
	HRESULT VarBstrFromBool(
		[in] VARIANT_BOOL boolIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] BSTR * pbstrOut);

	[entry("VarBstrFromI1")]
	HRESULT VarBstrFromI1(
		[in] CHAR cIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] BSTR *pbstrOut);
/*
	[entry("VarBstrFromUI2")]
	HRESULT VarBstrFromUI2(
		[in] USHORT uiIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] BSTR *pbstrOut);

	[entry("VarBstrFromUI4")]
	HRESULT VarBstrFromUI4(
		[in] ULONG ulIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] BSTR *pbstrOut);
*/
	[entry("VarBstrFromDec")]
	HRESULT VarBstrFromDec(
		[in] DECIMAL *pdecIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] BSTR *pbstrOut);

/*
	[entry("VarBoolFromUI1")]
	HRESULT VarBoolFromUI1(
		[in] BYTE bIn,
		[out] VARIANT_BOOL * pboolOut);
*/
	[entry("VarBoolFromI2")]
	HRESULT VarBoolFromI2(
		[in] SHORT sIn,
		[out] VARIANT_BOOL * pboolOut);

	[entry("VarBoolFromI4")]
	HRESULT VarBoolFromI4(
		[in] LONG lIn,
		[out] VARIANT_BOOL * pboolOut);

	[entry("VarBoolFromR4")]
	HRESULT VarBoolFromR4(
		[in] FLOAT fltIn,
		[out] VARIANT_BOOL * pboolOut);

	[entry("VarBoolFromR8")]
	HRESULT VarBoolFromR8(
		[in] DOUBLE dblIn,
		[out] VARIANT_BOOL * pboolOut);

	[entry("VarBoolFromDate")]
	HRESULT VarBoolFromDate(
		[in] DATE dateIn,
		[out] VARIANT_BOOL * pboolOut);

	[entry("VarBoolFromCy")]
	HRESULT VarBoolFromCy(
		[in] CURRENCY cyIn,
		[out] VARIANT_BOOL * pboolOut);

	[entry("VarBoolFromStr")]
	HRESULT VarBoolFromStr(
		[in] BSTR strIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] VARIANT_BOOL * pboolOut);

	[entry("VarBoolFromDisp")]
	HRESULT VarBoolFromDisp(
		[in] IDispatch * pdispIn,
		[in] LONG lcid,
		[out] VARIANT_BOOL * pboolOut);

	[entry("VarBoolFromI1")]
	HRESULT VarBoolFromI1(
		[in] CHAR cIn,
		[out] VARIANT_BOOL *pboolOut);
/*
	[entry("VarBoolFromUI2")]
	HRESULT VarBoolFromUI2(
		[in] USHORT uiIn,
		[out] VARIANT_BOOL *pboolOut);

	[entry("VarBoolFromUI4")]
	HRESULT VarBoolFromUI4(
		[in] ULONG ulIn,
		[out] VARIANT_BOOL *pboolOut);
*/
	[entry("VarBoolFromDec")]
	HRESULT VarBoolFromDec(
		[in] DECIMAL *pdecIn,
		[out] VARIANT_BOOL *pboolOut);

/*
	[entry("VarI1FromUI1")]
	HRESULT VarI1FromUI1(
		[in] BYTE bIn,
		[out] CHAR *pcOut);
*/
	[entry("VarI1FromI2")]
	HRESULT VarI1FromI2(
		[in] SHORT uiIn,
		[out] CHAR *pcOut);

	[entry("VarI1FromI4")]
	HRESULT VarI1FromI4(
		[in] LONG lIn,
		[out] CHAR *pcOut);

	[entry("VarI1FromR4")]
	HRESULT VarI1FromR4(
		[in] FLOAT fltIn,
		[out] CHAR *pcOut);

	[entry("VarI1FromR8")]
	HRESULT VarI1FromR8(
		[in] DOUBLE dblIn,
		[out] CHAR *pcOut);

	[entry("VarI1FromDate")]
	HRESULT VarI1FromDate(
		[in] DATE dateIn,
		[out] CHAR *pcOut);

	[entry("VarI1FromCy")]
	HRESULT VarI1FromCy(
		[in] CURRENCY cyIn,
		[out] CHAR *pcOut);

	[entry("VarI1FromStr")]
	HRESULT VarI1FromStr(
		[in] BSTR strIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] CHAR *pcOut);

	[entry("VarI1FromDisp")]
	HRESULT VarI1FromDisp(
		[in] IDispatch *pdispIn,
		[in] LONG lcid,
		[out] CHAR *pcOut);

	[entry("VarI1FromBool")]
	HRESULT VarI1FromBool(
		[in] VARIANT_BOOL boolIn,
		[out] CHAR *pcOut);
/*
	[entry("VarI1FromUI2")]
	HRESULT VarI1FromUI2(
		[in] USHORT uiIn,
		[out] CHAR *pcOut);

	[entry("VarI1FromUI4")]
	HRESULT VarI1FromUI4(
		[in] ULONG ulIn,
		[out] CHAR *pcOut);
*/
	[entry("VarI1FromDec")]
	HRESULT VarI1FromDec(
		[in] DECIMAL *pdecIn,
		[out] CHAR *pcOut);

/*
	[entry("VarUI2FromUI1")]
	HRESULT VarUI2FromUI1(
		[in] BYTE bIn,
		[out] USHORT *puiOut);

	[entry("VarUI2FromI2")]
	HRESULT VarUI2FromI2(
		[in] SHORT uiIn,
		[out] USHORT *puiOut);

	[entry("VarUI2FromI4")]
	HRESULT VarUI2FromI4(
		[in] LONG lIn,
		[out] USHORT *puiOut);

	[entry("VarUI2FromR4")]
	HRESULT VarUI2FromR4(
		[in] FLOAT fltIn,
		[out] USHORT *puiOut);

	[entry("VarUI2FromR8")]
	HRESULT VarUI2FromR8(
		[in] DOUBLE dblIn,
		[out] USHORT *puiOut);

	[entry("VarUI2FromDate")]
	HRESULT VarUI2FromDate(
		[in] DATE dateIn,
		[out] USHORT *puiOut);

	[entry("VarUI2FromCy")]
	HRESULT VarUI2FromCy(
		[in] CURRENCY cyIn,
		[out] USHORT *puiOut);

	[entry("VarUI2FromStr")]
	HRESULT VarUI2FromStr(
		[in] BSTR strIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] USHORT *puiOut);

	[entry("VarUI2FromDisp")]
	HRESULT VarUI2FromDisp(
		[in] IDispatch *pdispIn,
		[in] LONG lcid,
		[out] USHORT *puiOut);

	[entry("VarUI2FromBool")]
	HRESULT VarUI2FromBool(
		[in] VARIANT_BOOL boolIn,
		[out] USHORT *puiOut);

	[entry("VarUI2FromI1")]
	HRESULT VarUI2FromI1(
		[in] CHAR cIn,
		[out] USHORT *puiOut);

	[entry("VarUI2FromUI4")]
	HRESULT VarUI2FromUI4(
		[in] ULONG ulIn,
		[out] USHORT *puiOut);

	[entry("VarUI2FromDec")]
	HRESULT VarUI2FromDec(
		[in] DECIMAL *pdecIn,
		[out] USHORT *puiOut);


	[entry("VarUI4FromUI1")]
	HRESULT VarUI4FromUI1(
		[in] BYTE bIn,
		[out] ULONG *pulOut);

	[entry("VarUI4FromI2")]
	HRESULT VarUI4FromI2(
		[in] SHORT uiIn,
		[out] ULONG *pulOut);

	[entry("VarUI4FromI4")]
	HRESULT VarUI4FromI4(
		[in] LONG lIn,
		[out] ULONG *pulOut);

	[entry("VarUI4FromR4")]
	HRESULT VarUI4FromR4(
		[in] FLOAT fltIn,
		[out] ULONG *pulOut);

	[entry("VarUI4FromR8")]
	HRESULT VarUI4FromR8(
		[in] DOUBLE dblIn,
		[out] ULONG *pulOut);

	[entry("VarUI4FromDate")]
	HRESULT VarUI4FromDate(
		[in] DATE dateIn,
		[out] ULONG *pulOut);

	[entry("VarUI4FromCy")]
	HRESULT VarUI4FromCy(
		[in] CURRENCY cyIn,
		[out] ULONG *pulOut);

	[entry("VarUI4FromStr")]
	HRESULT VarUI4FromStr(
		[in] BSTR strIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] ULONG *pulOut);

	[entry("VarUI4FromDisp")]
	HRESULT VarUI4FromDisp(
		[in] IDispatch *pdispIn,
		[in] LONG lcid,
		[out] ULONG *pulOut);

	[entry("VarUI4FromBool")]
	HRESULT VarUI4FromBool(
		[in] VARIANT_BOOL boolIn,
		[out] ULONG *pulOut);

	[entry("VarUI4FromI1")]
	HRESULT VarUI4FromI1(
		[in] CHAR cIn,
		[out] ULONG *pulOut);

	[entry("VarUI4FromUI2")]
	HRESULT VarUI4FromUI2(
		[in] USHORT uiIn,
		[out] ULONG *pulOut);

	[entry("VarUI4FromDec")]
	HRESULT VarUI4FromDec(
		[in] DECIMAL *pdecIn,
		[out] ULONG *pulOut);
*/
/*
	[entry("VarDecFromUI1")]
	HRESULT VarDecFromUI1(
		[in] BYTE bIn,
		[out] DECIMAL *pdecOut);
*/
	[entry("VarDecFromI2")]
	HRESULT VarDecFromI2(
		[in] SHORT uiIn,
		[out] DECIMAL *pdecOut);

	[entry("VarDecFromI4")]
	HRESULT VarDecFromI4(
		[in] LONG lIn,
		[out] DECIMAL *pdecOut);

	[entry("VarDecFromR4")]
	HRESULT VarDecFromR4(
		[in] FLOAT fltIn,
		[out] DECIMAL *pdecOut);

	[entry("VarDecFromR8")]
	HRESULT VarDecFromR8(
		[in] DOUBLE dblIn,
		[out] DECIMAL *pdecOut);

	[entry("VarDecFromDate")]
	HRESULT VarDecFromDate(
		[in] DATE dateIn,
		[out] DECIMAL *pdecOut);

	[entry("VarDecFromCy")]
	HRESULT VarDecFromCy(
		[in] CURRENCY cyIn,
		[out] DECIMAL *pdecOut);

	[entry("VarDecFromStr")]
	HRESULT VarDecFromStr(
		[in] BSTR strIn,
		[in] LONG lcid,
		[in] LONG dwFlags,
		[out] DECIMAL *pdecOut);

	[entry("VarDecFromDisp")]
	HRESULT VarDecFromDisp(
		[in] IDispatch *pdispIn,
		[in] LONG lcid,
		[out] DECIMAL *pdecOut);

	[entry("VarDecFromBool")]
	HRESULT VarDecFromBool(
		[in] VARIANT_BOOL boolIn,
		[out] DECIMAL *pdecOut);

	[entry("VarDecFromI1")]
	HRESULT VarDecFromI1(
		[in] CHAR cIn,
		[out] DECIMAL *pdecOut);
/*
	[entry("VarDecFromUI2")]
	HRESULT VarDecFromUI2(
		[in] USHORT uiIn,
		[out] DECIMAL *pdecOut);

	[entry("VarDecFromUI4")]
	HRESULT VarDecFromUI4(
		[in] ULONG ulIn,
		[out] DECIMAL *pdecOut);
*/
        
    [entry("OleLoadPicture")]
    HRESULT OleLoadPicture(
        [in] IStream *lpstream,
        [in] LONG lSize,
        [in] BOOL fRunmode,
        [in] UUID *riid,
        [out, retval] IPicture **lplpvObj);

    [entry("OleLoadPictureEx")]
    HRESULT OleLoadPictureEx(
        [in] IStream *lpstream,
        [in] LONG lSize,
        [in] BOOL fRunmode,
        [in] UUID *riid,
        [in] LONG xSizeDesired,
        [in] LONG ySizeDesired,
        [in] stdole.LoadPictureConstants dwFlags,
        [out, retval] IPicture **lplpvObj);

    [entry("OleLoadPicturePath")]
    HRESULT OleLoadPicturePath(
        [in] LPWSTR szURLorPath,
	    [in] IUnknown *punkCaller,
        [in] LONG dwReserved,
	    [in] OLE_COLOR clrReserved,
        [in] UUID *riid,
        [out, retval] IPicture **ppvRet);

    [entry("OleLoadPictureFile")]
    HRESULT OleLoadPictureFile(
        [in] VARIANT varFileName,
        [out, retval] IPictureDisp **lplpdispPicture);

    [entry("OleLoadPictureFileEx")]
    HRESULT OleLoadPictureFileEx(
        [in] VARIANT varFileName,
        [in] LONG xSizeDesired,
        [in] LONG ySizeDesired,
        [in] stdole.LoadPictureConstants dwFlags,
        [out, retval] IPictureDisp **lplpdispPicture);

    [entry("OleSavePictureFile")]
    HRESULT OleSavePictureFile(
        [in] IPictureDisp *lpdispPicture,
        [in] BSTR bstrFileName);

    [entry("OleTranslateColor")]
    HRESULT OleTranslateColor(
        [in] OLE_COLOR clr,
        [in, defaultvalue(0)] LONG hpal,
        [out, retval] LONG *lpcolorref);

}