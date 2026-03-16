[
    dllname("shdocvw")
]
module shdocvw {

    [entry("DllGetVersion")]
    HRESULT DllGetVersion(
        [in, out] DLLVERSIONINFO2 *lpVI);
}
