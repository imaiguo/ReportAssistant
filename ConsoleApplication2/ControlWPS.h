#if !defined(_CONTROLWPS_H_)
#define _CONTROLWPS_H_
#include <atlbase.h>
#include <xstring>
#include <vector>


#include <comutil.h>
#pragma comment(lib,"comsupp.lib")
class CControlWPS  
{
public:
	CControlWPS();
	~CControlWPS();

public:
	BOOL OpenWPSWord(const std::wstring& File);
	BOOL getWPSWordText(std::wstring& strText);

	BOOL OpenWPSPPT(const std::wstring& File);
	BOOL getWPSPPTText(std::wstring& strText);

	BOOL OpenWPSExcel(const std::wstring& File);
	BOOL getWPSExcelText(std::wstring& strText);

	BOOL OpenSheet(const std::wstring& Sheet);
	BOOL getRowsAndColumn(__int64& rows, __int64& lolumn);

	BOOL ReadCell (std::wstring &CellValue, long column, long row);
	BOOL WriteCell (const std::wstring& CellValue, long column, long row);
	BOOL Commit(); // Save changes to spreadsheet
	void CloseWPS();
	inline void GetSheetNames (std::vector<std::wstring> &SheetNames) {SheetNames.clear(); SheetNames = m_SheetNames;}

	static std::wstring ToFormat(const wchar_t* fmt, ...);
	static BOOL IsInstallMicroSoftOffice();
	static BOOL IsInstallWPS();
	static std::wstring GetRegValue(HKEY hKeyType, DWORD dwType, LPCTSTR lpPath, LPCTSTR lpName);

private:
	IDispatch* m_pIDisp = NULL;
	VARIANT varWorkbook;
	VARIANT varSheets;
	VARIANT varActiveSheet;
	std::vector<std::wstring> m_SheetNames;

private:
	HRESULT GetProperty(IDispatch *pDisp, LPCOLESTR lpsz, VARIANT *pVar);
	HRESULT PutProperty(IDispatch *pDisp, LPCOLESTR lpsz, VARIANT *pVar);
	HRESULT GetPropertyN(IDispatch *pDisp, LPCOLESTR lpsz, VARIANT *varParams, int nParams, VARIANT *pVar);
	HRESULT PutPropertyN(IDispatch *pDisp, LPCOLESTR lpsz, VARIANT *varParams, int nParams, VARIANT *pVar);
	HRESULT Invoke0(IDispatch *pDisp, LPCOLESTR lpszName, VARIANT *pvarRet);
	HRESULT InvokeN(IDispatch *pDisp, LPCOLESTR lpszName, VARIANT *varParams, int nParams, VARIANT *pvarRet);
};

#endif // !defined(_CONTROLWPS_H_)
