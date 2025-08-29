
#include "ControlWPS.h"
#include <io.h>

#define CONSTSTRING_WPS_REG_KEY  L"Software\\Kingsoft\\Office\\6.0\\Common"
#define CONSTSTRING_MICROSOFT_OFFICE_REG_KEY L"PowerPoint.Application\\CurVer"

CControlWPS::CControlWPS() :
m_pIDisp(NULL)
{
	CoInitialize(NULL);
	::VariantInit(&varWorkbook);
	::VariantInit(&varSheets);
	::VariantInit(&varActiveSheet);
}

CControlWPS::~CControlWPS()
{
	CloseWPS();
	CoUninitialize();
}

BOOL CControlWPS::OpenWPSWord(const std::wstring& File)
{
	if (File.empty())
		return FALSE;

	CLSID clsid;
	// 获取WPS 文档的 CLSID
	HRESULT hr = CLSIDFromProgID(L"KWPS.Application", &clsid);
	if (FAILED(hr)) 
		return FALSE;

	// 通过CLSID启动WPS
	hr = CoCreateInstance(clsid, NULL, CLSCTX_LOCAL_SERVER, IID_IDispatch, (void**)&m_pIDisp);
	if (FAILED(hr)) 
		return FALSE;

	VARIANT varWorkbooks = { 0 };
	hr = GetProperty(m_pIDisp, L"Documents", &varWorkbooks);

	CComVariant varDocument[ 4 ];
	varDocument[ 1 ].vt = VT_BOOL;
	varDocument[ 1 ].boolVal = VARIANT_FALSE;
	varDocument[ 3 ].vt = VT_BSTR;
	varDocument[ 3 ].bstrVal = SysAllocString(File.c_str());
	hr = InvokeN(varWorkbooks.pdispVal, L"Open", varDocument, 4, &varWorkbook);
	::SysFreeString(varDocument[ 3 ].bstrVal);
	if (FAILED(hr)) 
		return FALSE;
	
	return TRUE;
}

BOOL CControlWPS::getWPSWordText(std::wstring& strText)
{
	HRESULT hr;
	VARIANT varRange = { 0 };
	hr = GetProperty(varWorkbook.pdispVal, L"Range", &varRange);
	if (FAILED(hr)) 
		return FALSE;

	VARIANT var = { 0 };
	hr = GetProperty(varRange.pdispVal, L"Text", &var);
	if (FAILED(hr)) 
		return FALSE;

	strText = _bstr_t(var.bstrVal);

	return TRUE;
}

BOOL CControlWPS::OpenWPSPPT(const std::wstring& File)
{
	if (File.empty())
		return FALSE;
	CLSID clsid;
	// 获取WPS 文档的 CLSID
	HRESULT hr = CLSIDFromProgID(L"KWPP.Application", &clsid);
	if (FAILED(hr))
		return FALSE;

	// 通过CLSID启动WPS
	hr = CoCreateInstance(clsid, NULL, CLSCTX_LOCAL_SERVER, IID_IDispatch, (void**)&m_pIDisp);
	if (FAILED(hr)) 
		return FALSE;

	// 使WPS可见
// 	VARIANT var = {0};
// 	var.vt = VT_BOOL;
// 	var.boolVal = VARIANT_TRUE;
// 	PutProperty(m_pIDisp, L"Visible", &var);

	VARIANT varWorkbooks = { 0 };
	hr = GetProperty(m_pIDisp, L"Presentations", &varWorkbooks);

	CComVariant varDocument[ 4 ];
	varDocument[ 1 ].vt = VT_BOOL;
	varDocument[ 1 ].boolVal = VARIANT_FALSE;
	varDocument[ 3 ].vt = VT_BSTR;
	varDocument[ 3 ].bstrVal = SysAllocString(File.c_str());
	hr = InvokeN(varWorkbooks.pdispVal, L"Open", varDocument, 4, &varWorkbook);
	::SysFreeString(varDocument[ 3 ].bstrVal);
	
	if (FAILED(hr)) 
		return FALSE;
}

BOOL CControlWPS::getWPSPPTText(std::wstring& strText)
{
	strText = L"";
	HRESULT hr;
	VARIANT varCells = { 0 };
	CComVariant varSlides = { 0 };
	hr = GetProperty(varWorkbook.pdispVal, L"Slides", &varSlides);
	if (FAILED(hr)) 
		return FALSE;
	
	VARIANT varCount = { 0 };
	hr = GetProperty(varSlides.pdispVal, L"Count", &varCount);
	if (FAILED(hr))
		return FALSE;
	
	long count_slides = varCount.lVal;
	for (long i = 1; i <= varCount.lVal; ++i)
	{
		// 获取Worksheet对象
		VARIANT varWorksheet = { 0 };
		CComVariant varItem[ 1 ];
		varItem[ 0 ].vt = VT_I4;
		varItem[ 0 ].lVal = i;
		hr = GetPropertyN(varSlides.pdispVal, L"Item", varItem, 1, &varWorksheet);
		if (FAILED(hr)) 
			return FALSE;

		VARIANT varShapes = { 0 };
		hr = GetProperty(varWorksheet.pdispVal, L"Shapes", &varShapes);
		if (FAILED(hr)) 
			return FALSE;

		VARIANT varcount_shapes = { 0 };
		hr = GetProperty(varShapes.pdispVal, L"Count", &varcount_shapes);
		int count_shapes = varcount_shapes.lVal;

		// 提取每张幻灯片中的shapes,并从shape中获得文本放到result.txt中
		for (int j = 1; j < (count_shapes + 1); ++j)
		{
			//VARIANT varshape[ 1 ];
			CComVariant varshapItem[ 1 ];
			varshapItem[ 0 ].vt = VT_I4;
			varshapItem[ 0 ].lVal = j;
			VARIANT varshape = { 0 };
			hr = GetPropertyN(varShapes.pdispVal, L"Item", varshapItem, 1, &varshape);

			VARIANT varHasTextFrame = { 0 };
			hr = GetProperty(varshape.pdispVal, L"HasTextFrame", &varHasTextFrame);
			if (varHasTextFrame.bVal)
			{
				VARIANT varTextFrame = { 0 };
				hr = GetProperty(varshape.pdispVal, L"TextFrame", &varTextFrame);

				VARIANT varTextRange = { 0 };
				hr = GetProperty(varTextFrame.pdispVal, L"TextRange", &varTextRange);


				VARIANT varText = { 0 };
				hr = GetProperty(varTextRange.pdispVal, L"Text", &varText);
				if (FAILED(hr))
					return FALSE;
				
				if(varText.bstrVal)
					strText += _bstr_t(varText.bstrVal);
			}
		}
	}
}

// 启动WPS表格
BOOL CControlWPS::OpenWPSExcel(const std::wstring& File)
{
	if (File.empty())
		return FALSE;

	CLSID clsid ; 
	// 获取WPS表格的 CLSID
	HRESULT hr = CLSIDFromProgID(L"KET.Application", &clsid);
	if(FAILED(hr)) 
		return FALSE;
	
	// 通过CLSID启动WPS
	hr = CoCreateInstance(clsid, NULL, CLSCTX_LOCAL_SERVER, IID_IDispatch, (void**)&m_pIDisp);
	if(FAILED(hr)) 
		return FALSE;

	// 使WPS可见
// 	VARIANT var = {0};
// 	var.vt = VT_BOOL;
// 	var.boolVal = VARIANT_TRUE;
// 	PutProperty(m_pIDisp, L"Visible", &var);

	// 获取Workbooks集合
	VARIANT varWorkbooks = {0};
	hr = GetProperty(m_pIDisp, L"Workbooks", &varWorkbooks);
	if(FAILED(hr)) 
		return FALSE;

	// 获取工作表
	CComVariant varDocument[4];
	varDocument[1].vt = VT_BOOL;
	varDocument[1].boolVal = VARIANT_FALSE;
	varDocument[3].vt = VT_BSTR;
	varDocument[3].bstrVal = SysAllocString(File.c_str());
	hr = InvokeN(varWorkbooks.pdispVal, L"Open", varDocument, 4, &varWorkbook);
	::SysFreeString(varDocument[3].bstrVal);
	if(FAILED(hr)) 
		return FALSE;

	// 获取Sheets集合
	hr = GetProperty(m_pIDisp, L"Sheets", &varSheets);
	if(FAILED(hr)) 
		return FALSE;

	// 获取Count集合
	VARIANT varCount = {0};
	hr = GetProperty(varSheets.pdispVal, L"Count", &varCount);
	if(FAILED(hr)) 
		return FALSE;

	for (long i=1; i<=varCount.lVal; ++i){
		// 获取Worksheet对象
		VARIANT varWorksheet = {0};
		CComVariant varItem[1];
		varItem[0].vt = VT_I4;
		varItem[0].lVal = i;
		hr = GetPropertyN(varSheets.pdispVal, L"Item", varItem,1,&varWorksheet);
		if(FAILED(hr)) 
			return FALSE;

		// 获取Name对象
		VARIANT varName = {0};
		hr = GetProperty(varWorksheet.pdispVal, L"Name", &varName);
		if(FAILED(hr)) 
			return FALSE;
		
		if(varName.bstrVal)
			m_SheetNames.emplace_back(_bstr_t(varName.bstrVal));
	}

	return TRUE;
}

BOOL CControlWPS::getWPSExcelText(std::wstring& strText)
{
	strText = L"";
	std::vector<std::wstring> SheetNames;
	GetSheetNames(SheetNames);
	for (auto&it:SheetNames)
	{
		OpenSheet(it);

		__int64 rows;
		__int64 column;
		getRowsAndColumn(rows, column);
		int j = 0, i = 0, k = 0;
		BOOL bRet;
		std::wstring value = L"";
		while (1){
			j = 0;
			while (1){
				value = L"";
				bRet = ReadCell(value, j, i);
				if (!bRet || j > column) 
					break;
				++j;
				if (!value.empty()
				  && value != L"(null)"){
					strText += value;
					strText += L" ";
// 					OutputDebugString(value);
// 					OutputDebugStringA(" ");
				}
				
				if (value.empty()
					|| value == L"(null)"){
					strText += L" ";
					//OutputDebugStringA(" ");
				}
			}
			strText += L"\n";
			//OutputDebugStringA("\n");
			++i;
			if (i > rows)
				break;
		}
	}
	return TRUE;
}

BOOL CControlWPS::OpenSheet(const std::wstring& Sheet)
{
	if(Sheet.empty()
		|| varSheets.vt == 0) 
		return FALSE;

	for (long i = 0; i < m_SheetNames.size(); ++i)
	{
		if (m_SheetNames[i] == Sheet){
			// 获取Worksheet对象
			CComVariant varItem[1];
			varItem[0].vt = VT_I4;
			varItem[0].lVal = i+1;
			HRESULT hr = GetPropertyN(varSheets.pdispVal, L"Item", varItem,1,&varActiveSheet);
			if(FAILED(hr)) 
				return FALSE;
			
			hr = Invoke0(varActiveSheet.pdispVal, L"Select", NULL);
			if(FAILED(hr)) 
				return FALSE;
			
			return TRUE;
		}
	}
	return FALSE;
}

BOOL CControlWPS::getRowsAndColumn(__int64& rows, __int64& lolumn)
{
	HRESULT hr;
	VARIANT varCount = { 0 };
	VARIANT varCells = { 0 };
	CComVariant varRange[ 2 ];
	varRange[ 0 ].vt = VT_I4;
	varRange[ 1 ].vt = VT_I4;
	hr = GetPropertyN(varActiveSheet.pdispVal, L"UsedRange", varRange, 0, &varCells);
	hr = GetPropertyN(varCells.pdispVal, L"Rows", varRange, 0, &varCells);
	hr = GetProperty(varCells.pdispVal, L"Count", &varCount);
	if (FAILED(hr)) return FALSE;
	rows = varCount.lVal;
	hr = GetPropertyN(varCells.pdispVal, L"Columns", varRange, 0, &varCells);
	hr = GetProperty(varCells.pdispVal, L"Count", &varCount);
	if (FAILED(hr)) return FALSE;
	lolumn = varCount.lVal;
	return TRUE;
}

BOOL CControlWPS::ReadCell (std::wstring &CellValue, long column, long row)
{
	// 获取Cells对象
	VARIANT varCells = {0};
	CComVariant varRange[2];
	varRange[0].vt = VT_I4;
	varRange[0].lVal = column+1;
	varRange[1].vt = VT_I4;
	varRange[1].lVal = row+1;
	HRESULT hr = GetPropertyN(varActiveSheet.pdispVal, L"Cells", varRange,2,&varCells);
	if(FAILED(hr)) 
		return FALSE;

	
	// 获取Value对象  
	VARIANT varValue = { 0 };
	hr = GetProperty(varCells.pdispVal, L"Value", &varValue);
	if (FAILED(hr)) 
		return FALSE;

	if (varValue.vt == VT_BSTR
	    && varValue.bstrVal){
		// 字符串
		CellValue = _bstr_t(varValue.bstrVal);
	}
	else if (varValue.vt == VT_R8){ 
		// 8字节的数字?
		CellValue = ToFormat(L"%f", varValue.dblVal);
	}

	return TRUE;
}

BOOL CControlWPS::WriteCell (const std::wstring& CellValue, long column, long row)
{
	if(varActiveSheet.vt == 0
	    || CellValue.empty()) 
		return FALSE;

	// 获取Cells对象
	VARIANT varCells = {0};
	CComVariant varRange[2];
	varRange[0].vt = VT_I4;
	varRange[0].lVal = column+1;
	varRange[1].vt = VT_I4;
	varRange[1].lVal = row+1;
	HRESULT hr = GetPropertyN(varActiveSheet.pdispVal, L"Cells", varRange,2,&varCells);
	if(FAILED(hr)) 
		return FALSE;

	// 获取Value对象
	VARIANT varValue = {0};
	varValue.vt = VT_BSTR;
	varValue.bstrVal = SysAllocString(CellValue.c_str());
	hr = PutProperty(varCells.pdispVal, L"Value", &varValue);
	::SysFreeString(varValue.bstrVal);
	if(FAILED(hr)) 
		return FALSE;

	return TRUE;
}

BOOL CControlWPS::Commit()
{
	if(varWorkbook.vt == 0) 
		return FALSE;

	HRESULT hr = Invoke0(varWorkbook.pdispVal, L"Save", NULL);
	if(FAILED(hr)) 
		return FALSE;

	return TRUE;
}

// 关闭WPS
void CControlWPS::CloseWPS()
{
	// 首先调用WPS表格的Quit方法
	Invoke0(m_pIDisp, L"Quit", NULL);
	if(m_pIDisp != NULL)
	{
		// 释放对象
		m_pIDisp->Release();
		m_pIDisp = NULL;
	}
}

std::wstring CControlWPS::ToFormat(const wchar_t* fmt, ...)
{
#define FORMAT_MSG_BUFFER_SIZE (204800)
	wchar_t l_szBuffer[FORMAT_MSG_BUFFER_SIZE + 1] = { 0 };
	va_list l_args;
	va_start(l_args, fmt);
	_vsnwprintf_s(l_szBuffer, FORMAT_MSG_BUFFER_SIZE, fmt, l_args);

	va_end(l_args);
	std::wstring l_strRet = l_szBuffer;
	return l_strRet;
}

BOOL CControlWPS::IsInstallMicroSoftOffice()
{
	std::wstring path = GetRegValue(HKEY_CLASSES_ROOT, REG_SZ, CONSTSTRING_MICROSOFT_OFFICE_REG_KEY, L"");
	if (path == L"")
		return FALSE;

	return TRUE;
}

BOOL CControlWPS::IsInstallWPS()
{
	std::wstring path = GetRegValue(HKEY_CURRENT_USER, REG_SZ, CONSTSTRING_WPS_REG_KEY, L"InstallRoot");
	if (L"" != path){
		path = path + L"\\office6\\wpp.exe";
		USES_CONVERSION;
		if ((_access(CW2A(path.c_str()), 0)) != -1)
			return TRUE;
	}

	return FALSE;
}

std::wstring CControlWPS::GetRegValue(HKEY hKeyType, DWORD dwType, LPCTSTR lpPath, LPCTSTR lpName)
{
	HKEY hKEY;
	DWORD dataSize = MAX_PATH;
	char data[MAX_PATH] = {0};
	std::string strValue("");
	if (RegOpenKeyEx(hKeyType, lpPath, NULL, KEY_READ, &hKEY) == ERROR_SUCCESS){
		long lRet = RegQueryValueEx(hKEY, lpName, NULL, &dwType, (LPBYTE)data, &dataSize);
		if (lRet == ERROR_SUCCESS){
			for (int i = 0; i < (int)dataSize; ++i){
				strValue = strValue + data[i];
			}
		}
		RegCloseKey(hKEY);        // 程序结束前要关闭已经打开的 hKEY。
	}
	else{
		RegCreateKeyEx(hKeyType, (LPCTSTR)lpPath, 0, NULL, NULL, KEY_WRITE, NULL, &hKEY, NULL);
		RegCloseKey(hKEY);        // 程序结束前要关闭已经打开的 hKEY。
	}
	std::wstring wstrValue((wchar_t*)strValue.data(), strValue.length() / 2);
	return wstrValue;
}

// 执行没有参数的方法
HRESULT CControlWPS::Invoke0(IDispatch *pDisp, LPCOLESTR lpszName, VARIANT *pvarRet)
{
	if(pDisp == NULL)
		return E_FAIL;

	HRESULT hr;
	DISPID dispid;
	hr = pDisp->GetIDsOfNames(IID_NULL, (LPOLESTR*)&lpszName, 1, LOCALE_USER_DEFAULT, &dispid);
	if (SUCCEEDED(hr)){
		DISPPARAMS dispparams = { NULL, NULL, 0, 0};
		return pDisp->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &dispparams, pvarRet, NULL, NULL);
		
	}
	
	return hr;
}

// 执行含有N个参数的方法
HRESULT CControlWPS::InvokeN(IDispatch *pDisp, LPCOLESTR lpszName, VARIANT *varParams, int nParams, VARIANT *pvarRet)
{
	unsigned int uArgErr;  
	EXCEPINFO ExcepInfo;

	if(pDisp == NULL)
		return E_FAIL;

	HRESULT hr;
	DISPID dispid;
	hr = pDisp->GetIDsOfNames(IID_NULL, (LPOLESTR*)&lpszName, 1, LOCALE_USER_DEFAULT, &dispid);
	if (SUCCEEDED(hr)){
		DISPPARAMS dispparams = { varParams, NULL, nParams, 0};
		hr = pDisp->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &dispparams, pvarRet, &ExcepInfo, &uArgErr);
		return hr;
	}
	
	return hr;
}

// 获取属性值
HRESULT CControlWPS::GetProperty(IDispatch *pDisp, LPCOLESTR lpsz, VARIANT *pVar)
{
	if(pDisp == NULL)
		return E_FAIL;

	DISPID dwDispID;
	pDisp->GetIDsOfNames(IID_NULL, (LPOLESTR*)&lpsz, 1, LOCALE_USER_DEFAULT, &dwDispID);
	DISPPARAMS dispparams = {NULL, NULL, 0, 0};
	
	return pDisp->Invoke(dwDispID, IID_NULL,
		LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET,
		&dispparams, pVar, NULL, NULL);
}

HRESULT CControlWPS::GetPropertyN(IDispatch *pDisp, LPCOLESTR lpsz, VARIANT *varParams, int nParams, VARIANT *pVar)
{
	unsigned int uArgErr;  
	EXCEPINFO ExcepInfo;

	if(pDisp == NULL)
		return E_FAIL;

	DISPID dwDispID;
	pDisp->GetIDsOfNames(IID_NULL, (LPOLESTR*)&lpsz, 1, LOCALE_USER_DEFAULT, &dwDispID);
	DISPPARAMS dispparams = { varParams, NULL, nParams, 0};
	
	HRESULT hr = pDisp->Invoke(dwDispID, IID_NULL,
		LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET,
		&dispparams, pVar, &ExcepInfo, &uArgErr);
		
	return hr;
}

// 设置属性值
HRESULT CControlWPS::PutProperty(IDispatch *pDisp, LPCOLESTR lpsz, VARIANT *pVar)
{
	if(pDisp == NULL)
		return E_FAIL;

	DISPID dwDispID;
	pDisp->GetIDsOfNames(IID_NULL, (LPOLESTR*)&lpsz, 1, LOCALE_USER_DEFAULT, &dwDispID);
	DISPPARAMS dispparams = {NULL, NULL, 1, 1};
	dispparams.rgvarg = pVar;
	DISPID dispidPut = DISPID_PROPERTYPUT;
	dispparams.rgdispidNamedArgs = &dispidPut;
	
	if (pVar->vt == VT_UNKNOWN || pVar->vt == VT_DISPATCH || 
		(pVar->vt & VT_ARRAY) || (pVar->vt & VT_BYREF)){
		HRESULT hr = pDisp->Invoke(dwDispID, IID_NULL,
			LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUTREF,
			&dispparams, NULL, NULL, NULL);
			
		if (SUCCEEDED(hr))
			return hr;
	}
	
	HRESULT hr = pDisp->Invoke(dwDispID, IID_NULL,
		LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT,
		&dispparams, NULL, NULL, NULL);
		
	return hr;
}

HRESULT CControlWPS::PutPropertyN(IDispatch *pDisp, LPCOLESTR lpsz, VARIANT *varParams, int nParams, VARIANT *pVar)
{
	if(pDisp == NULL)
		return E_FAIL;

	DISPID dwDispID;
	pDisp->GetIDsOfNames(IID_NULL, (LPOLESTR*)&lpsz, 1, LOCALE_USER_DEFAULT, &dwDispID);
	DISPPARAMS dispparams = { varParams, NULL, nParams, 0};
	dispparams.rgvarg = pVar;
	DISPID dispidPut = DISPID_PROPERTYPUT;
	dispparams.rgdispidNamedArgs = &dispidPut;
	
	if (pVar->vt == VT_UNKNOWN || pVar->vt == VT_DISPATCH || 
		(pVar->vt & VT_ARRAY) || (pVar->vt & VT_BYREF)){
		HRESULT hr = pDisp->Invoke(dwDispID, IID_NULL,
			LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUTREF,
			&dispparams, NULL, NULL, NULL);
			
		if (SUCCEEDED(hr))
			return hr;
	}
	
	HRESULT hr =  pDisp->Invoke(dwDispID, IID_NULL,
		LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT,
		&dispparams, NULL, NULL, NULL);
		
	return hr;
}