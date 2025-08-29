// ConsoleApplication2.cpp : 定义控制台应用程序的入口点。
//

#include "stdafx.h"
#include "ControlWPS.h"


int _tmain(int argc, _TCHAR* argv[])
{
	CControlWPS* m_DealData = new CControlWPS();
	std::wstring strText;

	m_DealData->OpenWPSPPT(L"C:\\Users\\r\\Desktop\\新建 PPTX 演示文稿.pptx");
	m_DealData->getWPSPPTText(strText);
	m_DealData->CloseWPS();

	m_DealData->OpenWPSWord(L"C:\\Users\\r\\Desktop\\数据恢复测试.docx");
	m_DealData->getWPSWordText(strText);
	m_DealData->CloseWPS();

	m_DealData->OpenWPSExcel(L"C:\\Users\\r\\Desktop\\印战书模板.xlsx");
	m_DealData->getWPSExcelText(strText);
	m_DealData->CloseWPS();

	if (m_DealData){
		delete m_DealData;
		m_DealData = nullptr;
	}

	return 0;
}

