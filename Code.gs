/**
 * 꿈마실캠프 '꿈꾸장터' 백엔드 (Google Apps Script)
 *
 * [초기 설정 방법]
 * 1. setupDreamMarketAuto() 함수를 1회 실행하여 시트(Items)와 Drive 사진 폴더를 자동 생성합니다.
 * 2. [배포] -> [새 배포] -> 유형: 웹 앱
 *    - 다음 사용자 권한으로 실행: 나
 *    - 액세스 권한이 있는 사용자: 모든 사용자
 * 3. 발급된 웹 앱 URL을 index.html의 API_URL에 입력합니다.
 */

const SHEET_NAME = 'Items';
const DRIVE_FOLDER_NAME = '꿈꾸장터_사진';
const PROP_FOLDER_ID = 'DRIVE_FOLDER_ID';
const ALLOWED_CATEGORIES = ['도서/문구', '장난감/취미', '의류/잡화', '생활/기타'];
const DEFAULT_SALE_TYPE = '중고물품';
const FAMILY_MADE_SALE_TYPE = '직접 생산 물품';
const LEGACY_SALE_TYPE_MAP = {
  '중고물품': DEFAULT_SALE_TYPE,
  '일반 현장 거래': DEFAULT_SALE_TYPE,
  '직접 생산 물품': FAMILY_MADE_SALE_TYPE,
  'Made by 꿈마실 가족': FAMILY_MADE_SALE_TYPE
};
const ALLOWED_SALE_TYPES = [DEFAULT_SALE_TYPE, FAMILY_MADE_SALE_TYPE];
const HEADERS = [
  'id',
  'sellerName',
  'category',
  'title',
  'description',
  'imageUrl',
  'imageFileId',
  'likes',
  'status',
  'password',
  'createdAt',
  'saleType',
  'price'
];

/**
 * 구글 시트(Items 탭 및 헤더)와 구글 드라이브 사진 저장 폴더(링크 공개 권한)를 자동 생성하고
 * 폴더 ID를 PropertiesService에 저장합니다.
 */
function setupDreamMarketAuto() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('활성 스프레드시트를 찾을 수 없습니다. 스프레드시트에 연결된 Apps Script에서 실행해 주세요.');
  }

  // 1. Items 시트 생성 또는 재사용
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    const sheets = ss.getSheets();
    // 기본 빈 시트만 있다면 이름 변경하여 깔끔하게 사용
    if (sheets.length === 1 && sheets[0].getLastRow() === 0 && sheets[0].getLastColumn() === 0) {
      sheet = sheets[0];
      sheet.setName(SHEET_NAME);
    } else {
      sheet = ss.insertSheet(SHEET_NAME);
    }
  }

  // 헤더 초기화 및 신규 컬럼(saleType, price) 보강
  ensureSheetHeaders_(sheet);

  // 비밀번호 컬럼(J열), 판매금액 컬럼(M열)을 텍스트 서식으로 고정하여 앞자리 0 및 자유 텍스트 보존
  sheet.getRange('J:J').setNumberFormat('@');
  sheet.getRange('M:M').setNumberFormat('@');

  // 2. 구글 드라이브 사진 저장 폴더 생성 또는 재사용
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty(PROP_FOLDER_ID);
  let folder = null;

  if (folderId) {
    try {
      const existing = DriveApp.getFolderById(folderId);
      if (existing && !existing.isTrashed()) {
        folder = existing;
      }
    } catch (err) {
      folder = null;
    }
  }

  if (!folder) {
    folder = DriveApp.createFolder(DRIVE_FOLDER_NAME);
    folderId = folder.getId();
    props.setProperty(PROP_FOLDER_ID, folderId);
  }

  // 링크가 있는 모든 사용자 보기 권한 설정
  folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const result = {
    ok: true,
    spreadsheetId: ss.getId(),
    sheetName: sheet.getName(),
    folderId: folderId,
    folderName: folder.getName(),
    folderUrl: folder.getUrl()
  };

  Logger.log('꿈꾸장터 초기 설정 완료: ' + JSON.stringify(result));
  return result;
}

/**
 * GET 요청 처리: 물품 목록 조회 / 상태 확인
 */
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : 'list';

    if (action === 'health') {
      const folderId = PropertiesService.getScriptProperties().getProperty(PROP_FOLDER_ID);
      return jsonResponse({
        ok: true,
        status: 'ready',
        folderConfigured: Boolean(folderId)
      });
    }

    if (action === 'list') {
      return jsonResponse({
        ok: true,
        items: getAllItems_()
      });
    }

    return jsonResponse({ ok: false, error: '지원하지 않는 요청입니다.' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}

/**
 * POST 요청 처리: 물품 등록, 찜하기, 판매완료/판매중 변경, 삭제
 * (CORS preflight를 피하기 위해 프론트엔드에서 text/plain JSON 문자열로 전송)
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ ok: false, error: '요청 본문이 비어 있습니다.' });
    }

    const payload = JSON.parse(e.postData.contents);
    const action = String(payload.action || '');

    switch (action) {
      case 'create':
        return jsonResponse(createItem_(payload));
      case 'verifyPin':
        return jsonResponse(verifyItemPin_(payload));
      case 'update':
        return jsonResponse(updateItem_(payload));
      case 'like':
        return jsonResponse(toggleLike_(payload));
      case 'status':
        return jsonResponse(updateStatus_(payload));
      case 'delete':
        return jsonResponse(deleteItem_(payload));
      default:
        return jsonResponse({ ok: false, error: '알 수 없는 작업(action)입니다.' });
    }
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {}
  }
}

/**
 * 시트 헤더 초기화 및 기존 시트에 신규 컬럼(saleType, price) 자동 보강
 */
function ensureSheetHeaders_(sheet) {
  if (sheet.getMaxColumns() < HEADERS.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), HEADERS.length - sheet.getMaxColumns());
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange
      .setFontWeight('bold')
      .setBackground('#F97316')
      .setFontColor('#FFFFFF')
      .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, HEADERS.length, 140);
    sheet.setColumnWidth(5, 260); // description
    sheet.setColumnWidth(6, 240); // imageUrl
    sheet.setColumnWidth(12, 160); // saleType
    sheet.setColumnWidth(13, 150); // price
    return;
  }

  const currentHeaders = sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  let updated = false;
  for (let i = 0; i < HEADERS.length; i++) {
    if (!String(currentHeaders[i] || '').trim()) {
      const cell = sheet.getRange(1, i + 1);
      cell.setValue(HEADERS[i]);
      cell
        .setFontWeight('bold')
        .setBackground('#F97316')
        .setFontColor('#FFFFFF')
        .setHorizontalAlignment('center');
      if (i === 11) sheet.setColumnWidth(12, 160);
      if (i === 12) {
        sheet.setColumnWidth(13, 150);
        sheet.getRange('M:M').setNumberFormat('@');
      }
      updated = true;
    }
  }
  if (updated) {
    sheet.getRange('M:M').setNumberFormat('@');
  }
}

/**
 * 판매 유형 정규화 (기존 데이터 및 이전 명칭 호환)
 */
function normalizeSaleType_(raw) {
  const val = String(raw || '').trim();
  if (val === FAMILY_MADE_SALE_TYPE || val === 'Made by 꿈마실 가족') {
    return FAMILY_MADE_SALE_TYPE;
  }
  return DEFAULT_SALE_TYPE;
}

/**
 * Items 시트 가져오기 (없으면 자동 설정 실행)
 */
function getItemsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    setupDreamMarketAuto();
    sheet = ss.getSheetByName(SHEET_NAME);
  } else {
    ensureSheetHeaders_(sheet);
  }
  return sheet;
}

/**
 * 드라이브 사진 폴더 가져오기 (없으면 자동 설정 실행)
 */
function getPhotoFolder_() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty(PROP_FOLDER_ID);
  if (folderId) {
    try {
      const folder = DriveApp.getFolderById(folderId);
      if (folder && !folder.isTrashed()) {
        return folder;
      }
    } catch (_) {}
  }
  const setup = setupDreamMarketAuto();
  return DriveApp.getFolderById(setup.folderId);
}

/**
 * 전체 물품 조회 (비밀번호 제외, 최신순)
 */
function getAllItems_() {
  const sheet = getItemsSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [];
  }

  const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  const items = [];

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (!row[0]) continue;
    const saleType = normalizeSaleType_(row[11]);
    const price = saleType === FAMILY_MADE_SALE_TYPE ? String(row[12] || '').trim() : '';
    items.push({
      id: String(row[0]),
      sellerName: String(row[1] || ''),
      category: String(row[2] || '생활/기타'),
      title: String(row[3] || ''),
      description: String(row[4] || ''),
      imageUrl: String(row[5] || ''),
      imageFileId: String(row[6] || ''),
      likes: Number(row[7]) || 0,
      status: String(row[8] || 'available'),
      createdAt: row[10] ? String(row[10]) : '',
      saleType: saleType,
      price: price
    });
  }

  // 최신 등록순 정렬
  items.reverse();
  return items;
}

/**
 * 새 물품 등록
 */
function createItem_(payload) {
  const sellerName = String(payload.sellerName || '').trim();
  const category = String(payload.category || '').trim();
  const saleTypeRaw = String(payload.saleType || '').trim();
  const saleType = saleTypeRaw ? (LEGACY_SALE_TYPE_MAP[saleTypeRaw] || saleTypeRaw) : DEFAULT_SALE_TYPE;
  const priceRaw = String(payload.price || '').trim();
  const price = saleType === FAMILY_MADE_SALE_TYPE ? priceRaw : '';
  const title = String(payload.title || '').trim();
  const description = String(payload.description || '').trim();
  const password = String(payload.password || '').trim();
  const imageBase64 = String(payload.imageBase64 || '').trim();

  if (!sellerName || sellerName.length > 30) {
    return { ok: false, error: '판매자 이름을 입력해 주세요 (최대 30자).' };
  }
  if (ALLOWED_CATEGORIES.indexOf(category) === -1) {
    return { ok: false, error: '올바른 카테고리를 선택해 주세요.' };
  }
  if (ALLOWED_SALE_TYPES.indexOf(saleType) === -1) {
    return { ok: false, error: '올바른 판매 유형을 선택해 주세요.' };
  }
  if (price.length > 40) {
    return { ok: false, error: '판매금액은 40자 이내로 입력해 주세요.' };
  }
  if (!title || title.length > 60) {
    return { ok: false, error: '물품명을 입력해 주세요 (최대 60자).' };
  }
  if (!description || description.length > 500) {
    return { ok: false, error: '물품 소개글을 입력해 주세요 (최대 500자).' };
  }
  if (!/^\d{4}$/.test(password)) {
    return { ok: false, error: '비밀번호는 숫자 4자리로 입력해 주세요.' };
  }
  if (!imageBase64) {
    return { ok: false, error: '물품 사진을 등록해 주세요.' };
  }

  // Base64 데이터 URL 파싱 및 Drive 업로드
  const cleanedBase64 = imageBase64.replace(/^data:image\/[a-zA-Z0-9.+-]+;base64,/, '');
  const bytes = Utilities.base64Decode(cleanedBase64);
  const id = 'item_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6);
  const fileName = id + '.jpg';

  const folder = getPhotoFolder_();
  const blob = Utilities.newBlob(bytes, 'image/jpeg', fileName);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const fileId = file.getId();
  const imageUrl = 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1000';
  const createdAt = new Date().toISOString();

  const sheet = getItemsSheet_();
  // 비밀번호 앞자리 0 및 판매금액 자유 텍스트 보존을 위해 작은따옴표(')를 붙여 텍스트로 저장
  sheet.appendRow([
    id,
    sellerName,
    category,
    title,
    description,
    imageUrl,
    fileId,
    0,
    'available',
    "'" + password,
    createdAt,
    saleType,
    price ? "'" + price : ''
  ]);

  return {
    ok: true,
    item: {
      id: id,
      sellerName: sellerName,
      category: category,
      title: title,
      description: description,
      imageUrl: imageUrl,
      imageFileId: fileId,
      likes: 0,
      status: 'available',
      createdAt: createdAt,
      saleType: saleType,
      price: price
    }
  };
}

/**
 * 비밀번호 사전 확인 (수정 화면 진입 전 검증)
 */
function verifyItemPin_(payload) {
  const id = String(payload.id || '').trim();
  const password = String(payload.password || '').trim();

  const found = findRowById_(id);
  if (!found) {
    return { ok: false, error: '해당 물품을 찾을 수 없습니다.' };
  }
  if (!verifyPassword_(found.rowValues[9], password)) {
    return { ok: false, error: '비밀번호가 일치하지 않습니다.' };
  }
  return { ok: true, id: id };
}

/**
 * 비밀번호 확인 후 물품 정보 수정 (사진은 새로 올린 경우에만 교체)
 */
function updateItem_(payload) {
  const id = String(payload.id || '').trim();
  const password = String(payload.password || '').trim();
  const sellerName = String(payload.sellerName || '').trim();
  const category = String(payload.category || '').trim();
  const title = String(payload.title || '').trim();
  const description = String(payload.description || '').trim();
  const imageBase64 = String(payload.imageBase64 || '').trim();

  const found = findRowById_(id);
  if (!found) {
    return { ok: false, error: '해당 물품을 찾을 수 없습니다.' };
  }
  if (!verifyPassword_(found.rowValues[9], password)) {
    return { ok: false, error: '비밀번호가 일치하지 않습니다.' };
  }

  const saleTypeRaw = String(payload.saleType || '').trim();
  const saleType = saleTypeRaw ? (LEGACY_SALE_TYPE_MAP[saleTypeRaw] || saleTypeRaw) : normalizeSaleType_(found.rowValues[11]);
  const priceRaw = String(payload.price || '').trim();
  const price = saleType === FAMILY_MADE_SALE_TYPE ? priceRaw : '';

  if (!sellerName || sellerName.length > 30) {
    return { ok: false, error: '판매자 이름을 입력해 주세요 (최대 30자).' };
  }
  if (ALLOWED_CATEGORIES.indexOf(category) === -1) {
    return { ok: false, error: '올바른 카테고리를 선택해 주세요.' };
  }
  if (ALLOWED_SALE_TYPES.indexOf(saleType) === -1) {
    return { ok: false, error: '올바른 판매 유형을 선택해 주세요.' };
  }
  if (price.length > 40) {
    return { ok: false, error: '판매금액은 40자 이내로 입력해 주세요.' };
  }
  if (!title || title.length > 60) {
    return { ok: false, error: '물품명을 입력해 주세요 (최대 60자).' };
  }
  if (!description || description.length > 500) {
    return { ok: false, error: '물품 소개글을 입력해 주세요 (최대 500자).' };
  }

  let imageUrl = String(found.rowValues[5] || '');
  let imageFileId = String(found.rowValues[6] || '');
  const oldFileId = imageFileId;

  if (imageBase64) {
    const cleanedBase64 = imageBase64.replace(/^data:image\/[a-zA-Z0-9.+-]+;base64,/, '');
    const bytes = Utilities.base64Decode(cleanedBase64);
    const fileName = id + '_' + Date.now() + '.jpg';

    const folder = getPhotoFolder_();
    const blob = Utilities.newBlob(bytes, 'image/jpeg', fileName);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    imageFileId = file.getId();
    imageUrl = 'https://drive.google.com/thumbnail?id=' + imageFileId + '&sz=w1000';

    if (oldFileId && oldFileId !== imageFileId) {
      try {
        DriveApp.getFileById(oldFileId).setTrashed(true);
      } catch (_) {}
    }
  }

  // sellerName, category, title, description, imageUrl, imageFileId (B~G열) 일괄 수정
  found.sheet.getRange(found.rowIndex, 2, 1, 6).setValues([[
    sellerName,
    category,
    title,
    description,
    imageUrl,
    imageFileId
  ]]);

  // saleType, price (L~M열) 수정
  found.sheet.getRange(found.rowIndex, 12, 1, 2).setValues([[
    saleType,
    price ? "'" + price : ''
  ]]);

  return {
    ok: true,
    item: {
      id: id,
      sellerName: sellerName,
      category: category,
      title: title,
      description: description,
      imageUrl: imageUrl,
      imageFileId: imageFileId,
      likes: Number(found.rowValues[7]) || 0,
      status: String(found.rowValues[8] || 'available'),
      createdAt: found.rowValues[10] ? String(found.rowValues[10]) : '',
      saleType: saleType,
      price: price
    }
  };
}

/**
 * 찜하기 증가/취소 처리
 */
function toggleLike_(payload) {
  const id = String(payload.id || '').trim();
  const delta = Number(payload.delta) === -1 ? -1 : 1;

  const found = findRowById_(id);
  if (!found) {
    return { ok: false, error: '해당 물품을 찾을 수 없습니다.' };
  }

  const currentLikes = Number(found.rowValues[7]) || 0;
  const nextLikes = Math.max(0, currentLikes + delta);
  found.sheet.getRange(found.rowIndex, 8).setValue(nextLikes);

  return {
    ok: true,
    id: id,
    likes: nextLikes
  };
}

/**
 * 비밀번호 확인 후 판매 상태 변경 (sold / available)
 */
function updateStatus_(payload) {
  const id = String(payload.id || '').trim();
  const password = String(payload.password || '').trim();
  const nextStatus = payload.status === 'available' ? 'available' : 'sold';

  const found = findRowById_(id);
  if (!found) {
    return { ok: false, error: '해당 물품을 찾을 수 없습니다.' };
  }

  if (!verifyPassword_(found.rowValues[9], password)) {
    return { ok: false, error: '비밀번호가 일치하지 않습니다.' };
  }

  found.sheet.getRange(found.rowIndex, 9).setValue(nextStatus);

  return {
    ok: true,
    id: id,
    status: nextStatus
  };
}

/**
 * 비밀번호 확인 후 물품 삭제 (시트 행 삭제 + 드라이브 사진 휴지통 이동)
 */
function deleteItem_(payload) {
  const id = String(payload.id || '').trim();
  const password = String(payload.password || '').trim();

  const found = findRowById_(id);
  if (!found) {
    return { ok: false, error: '해당 물품을 찾을 수 없습니다.' };
  }

  if (!verifyPassword_(found.rowValues[9], password)) {
    return { ok: false, error: '비밀번호가 일치하지 않습니다.' };
  }

  const fileId = String(found.rowValues[6] || '').trim();
  found.sheet.deleteRow(found.rowIndex);

  if (fileId) {
    try {
      DriveApp.getFileById(fileId).setTrashed(true);
    } catch (_) {}
  }

  return {
    ok: true,
    id: id
  };
}

/**
 * ID로 행 찾기
 */
function findRowById_(id) {
  if (!id) return null;
  const sheet = getItemsSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;

  const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]) === id) {
      return {
        sheet: sheet,
        rowIndex: i + 2,
        rowValues: values[i]
      };
    }
  }
  return null;
}

/**
 * 4자리 숫자 비밀번호 비교 (앞자리 0 안전 처리)
 */
function verifyPassword_(storedValue, inputPassword) {
  const input = String(inputPassword || '').trim();
  if (!/^\d{4}$/.test(input)) return false;

  let stored = String(storedValue === null || storedValue === undefined ? '' : storedValue).trim();
  if (/^\d{1,4}$/.test(stored)) {
    stored = stored.padStart(4, '0');
  }
  return stored === input;
}

/**
 * JSON 응답 헬퍼
 */
function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
