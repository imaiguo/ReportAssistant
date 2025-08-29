// ConsoleApplication2.cpp : 定义控制台应用程序的入口点。
//

#include "ControlWPS.h"

#include <iostream>

int main(int argc, _TCHAR* argv[]){
	CControlWPS* m_DealData = new CControlWPS();
	std::wstring strText = L"";

	m_DealData->OpenWPSPPT(L"C:\\Test\\PPTX.pptx");
	m_DealData->getWPSPPTText(strText);
	std::wcout<< strText<< std::endl << std::flush;
	m_DealData->CloseWPS();

	m_DealData->OpenWPSWord(L"C:\\Test\\数据恢复测试.docx");
	strText.clear();
	m_DealData->getWPSWordText(strText);
	std::wcout << strText << std::endl << std::flush;
	m_DealData->CloseWPS();

	m_DealData->OpenWPSExcel(L"C:\\Test\\印战书模板.xlsx");
	strText.clear();
	m_DealData->getWPSExcelText(strText);
	std::wcout << strText << std::endl << std::flush;
	m_DealData->CloseWPS();

	if (m_DealData){
		delete m_DealData;
		m_DealData = nullptr;
	}

	return 0;
}

