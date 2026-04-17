/**
 * POST 요청을 처리하여 청구서 데이터를 스프레드시트에 등록합니다.
 * HTTP 상태 코드는 항상 200을 반환합니다.
 * 처리 결과는 응답 본문의 status 필드로 판단하세요.
 */
function doPost(e) {
  try {
    const postData = JSON.parse(e.postData.contents);
    add_sheet(postData);
    return createResponse(200, "청구서 데이터가 정상적으로 추가되었습니다");
  } catch (error) {
    return createResponse(400, "오류 발생: " + error.message);
  }
}

/**
 * 스프레드시트에 청구서 데이터를 추가합니다.
 * 시트가 비어 있으면 헤더를 추가하고, 데이터는 새 행으로 추가됩니다.
 */
function add_sheet(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const headers = ["청구번호", "거래처명", "청구금액", "지급기한"];
  const keys = ["invoiceNumber", "clientName", "invoiceAmount", "paymentDueDate"];

  // 헤더 확인 및 추가
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }

  // 데이터를 배열로 변환
  const rowData = keys.map(key => data[key] || "");

  // 새 행에 데이터 추가
  const nextRow = sheet.getLastRow() + 1;
  sheet.getRange(nextRow, 1, 1, keys.length).setValues([rowData]);
}

/**
 * API 응답을 생성합니다.
 */
function createResponse(status, message) {
  return ContentService.createTextOutput(
    JSON.stringify({
      status: status,
      message: message,
    })
  ).setMimeType(ContentService.MimeType.JSON);
}

/**
 * API 동작 확인용 테스트 함수입니다.
 * 정상 동작 케이스를 실행합니다.
 */
function test_add_sheet() {
  const testData = {
    "invoiceNumber": "INV-001",
    "clientName": "테스트 주식회사",
    "invoiceAmount": "100000",
    "paymentDueDate": "2024-12-31",
  };
  const testEvent = {
    postData: {
      contents: JSON.stringify(testData),
    },
  };
  const response = doPost(testEvent);
  Logger.log(response.getContent());
}
