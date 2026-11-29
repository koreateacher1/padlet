/**
 * ============================================================================
 * 강의 결과물 공유 웹 대시보드 - Google Apps Script 백엔드 (Code.gs)
 * 개발자: 가치있는 미래교육 연구소 대표 김병찬
 * ============================================================================
 */

const SPREADSHEET_ID = '1NxoiCTIN7fHcn1PDSt-uJhCWt6jADXcy8AcG5Pzkdrc';
const SPREADSHEET_URL = 'https://docs.google.com/spreadsheets/d/1NxoiCTIN7fHcn1PDSt-uJhCWt6jADXcy8AcG5Pzkdrc/edit?gid=0#gid=0';
const SHEET_SETTINGS = '설정';
const SHEET_RESULTS = '결과물';

/**
 * 시트명 앞뒤 공백이 있더라도 안전하게 시트를 찾는 헬퍼 함수
 */
function getSheetByTrimmedName_(ss, targetName) {
  const exact = ss.getSheetByName(targetName);
  if (exact) return exact;
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (String(sheets[i].getName()).trim() === targetName) {
      return sheets[i];
    }
  }
  return null;
}

/**
 * 웹앱 GET 요청 처리 (index.html 렌더링 + 초기 데이터 서버 사이드 직접 주입)
 * 접속 즉시 대시보드가 표시되도록 초기 데이터를 템플릿에 포함하여 전달
 */
function doGet(e) {
  let pageTitle = '강의 결과물 공유 대시보드';
  let initialData = { success: false, error: '초기 데이터를 불러오지 못했습니다.' };

  try {
    initialData = getDashboardData();
    if (initialData && initialData.success && initialData.settings && initialData.settings.organization) {
      pageTitle = initialData.settings.organization + ' - 강의 결과물 공유 대시보드';
    }
  } catch (err) {
    initialData = { success: false, error: err && err.message ? err.message : '초기화 오류가 발생했습니다.' };
  }

  const template = HtmlService.createTemplateFromFile('index');
  template.initialDataJson = JSON.stringify(initialData).replace(/</g, '\\u003c');

  return template.evaluate()
    .setTitle(pageTitle)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no');
}

/**
 * 시트명 "설정"에서 실시간 설정 데이터 읽기
 * - A2: 관리자 인증번호
 * - B2: 강의대상 단체명 (프로그램 타이틀)
 * - C2:C: 카테고리 목록 (1행 헤더 제외)
 * - D2:D: 카테고리별 관리자 인증 필요 여부 체크박스 (TRUE/FALSE)
 * - E2: 첨부파일 업로드 최대 용량 (MB)
 */
function readSettings_() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = getSheetByTrimmedName_(ss, SHEET_SETTINGS);
    if (!sheet) {
      throw new Error('환경 설정 데이터를 불러올 수 없습니다.');
    }

    const lastRow = Math.max(sheet.getLastRow(), 2);
    const values = sheet.getRange(2, 1, lastRow - 1, 5).getValues();

    const adminCode = values[0][0] !== undefined && values[0][0] !== null ? String(values[0][0]).trim() : '';
    const organization = values[0][1] !== undefined && values[0][1] !== null ? String(values[0][1]).trim() : '강의 결과물 공유';
    const rawMaxMb = Number(values[0][4]);
    const maxFileSizeMB = !isNaN(rawMaxMb) && rawMaxMb > 0 ? rawMaxMb : 10; // 기본값 10MB

    const categories = [];
    for (let i = 0; i < values.length; i++) {
      const catName = values[i][2] !== undefined && values[i][2] !== null ? String(values[i][2]).trim() : '';
      if (catName !== '') {
        const isLocked = values[i][3] === true || String(values[i][3]).toUpperCase() === 'TRUE';
        categories.push({
          name: catName,
          requiresAdmin: isLocked
        });
      }
    }

    return {
      adminCode: adminCode,
      organization: organization,
      categories: categories,
      maxFileSizeMB: maxFileSizeMB
    };
  } catch (err) {
    throw new Error('설정 정보를 불러오는 중 오류가 발생했습니다.');
  }
}

/**
 * 시트명 "결과물"에서 공개된 결과물 데이터 읽기
 * - A: 타임스탬프, B: 작성자, C: 결과물제목, D: 결과물링크, E: 카테고리, F: 설명, G: 공개여부
 */
function readResults_() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = getSheetByTrimmedName_(ss, SHEET_RESULTS);
    if (!sheet) {
      throw new Error('결과물 데이터를 불러올 수 없습니다.');
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return [];
    }

    const values = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
    const results = [];

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const timestamp = row[0];
      const author = String(row[1] || '').trim();
      const title = String(row[2] || '').trim();
      const link = String(row[3] || '').trim();
      const category = String(row[4] || '').trim();
      const description = String(row[5] || '').trim();
      const visibility = row[6];

      // 제목과 작성자가 모두 비어있는 빈 행은 건너뜀
      if (!title && !author && !link && !description) continue;

      // 공개여부(G열) 체크: FALSE, 'FALSE', '비공개', 'N', '숨김'이면 블라인드 처리
      const isHidden =
        visibility === false ||
        String(visibility).trim().toUpperCase() === 'FALSE' ||
        String(visibility).trim() === '비공개' ||
        String(visibility).trim().toUpperCase() === 'N' ||
        String(visibility).trim() === '숨김';

      if (isHidden) continue;

      // 타임스탬프 포맷팅
      let formattedTime = '';
      if (timestamp instanceof Date) {
        formattedTime = Utilities.formatDate(timestamp, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
      } else {
        formattedTime = String(timestamp || '');
      }

      // 결과물 유형 자동 판별 (drive 파일 / 일반 링크 / 텍스트)
      let type = 'text';
      if (link && /^https?:\/\//i.test(link)) {
        if (link.indexOf('drive.google.com') !== -1) {
          type = 'file';
        } else {
          type = 'link';
        }
      }

      results.push({
        id: 'row_' + (i + 2),
        timestamp: formattedTime,
        author: author || '익명',
        title: title || '제목 없음',
        link: link,
        category: category || '기타',
        description: description,
        type: type
      });
    }

    // 최신 제출물이 가장 먼저 보이도록 역순 정렬
    return results.reverse();
  } catch (err) {
    throw new Error('결과물 목록을 불러오는 중 오류가 발생했습니다.');
  }
}

/**
 * 프론트엔드 초기 로드 및 실시간 동기화용 통합 데이터 반환
 * (외부 단축 URL API 호출을 분리하여 초기 로딩 속도 및 안정성 확보)
 */
function getDashboardData() {
  try {
    const settings = readSettings_();
    const results = readResults_();
    let webAppUrl = '';
    try {
      webAppUrl = ScriptApp.getService().getUrl() || '';
    } catch (e) {
      webAppUrl = '';
    }

    let cachedShortUrl = '';
    try {
      const props = PropertiesService.getScriptProperties();
      if (webAppUrl && props.getProperty('CACHED_LONG_URL_V2') === webAppUrl) {
        const candidate = props.getProperty('CACHED_SHORT_URL_V2') || '';
        if (candidate && candidate.indexOf('tinyurl.com') === -1) {
          cachedShortUrl = candidate;
        }
      }
    } catch (e) {
      cachedShortUrl = '';
    }

    return {
      success: true,
      settings: {
        organization: settings.organization,
        categories: settings.categories,
        maxFileSizeMB: settings.maxFileSizeMB,
        hasAdminCode: settings.adminCode.length > 0
      },
      results: results,
      shareInfo: {
        webAppUrl: webAppUrl,
        shortUrl: cachedShortUrl || webAppUrl
      },
      syncedAt: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm:ss')
    };
  } catch (err) {
    return {
      success: false,
      error: err.message
    };
  }
}

/**
 * 단축 URL을 백그라운드에서 비동기 생성 (초기 로딩 차단 방지)
 */
function getShareShortUrl() {
  try {
    const webAppUrl = ScriptApp.getService().getUrl() || '';
    if (!webAppUrl) return { success: false, shortUrl: '' };
    const shortUrl = getOrCreateShortUrl_(webAppUrl);
    return {
      success: true,
      webAppUrl: webAppUrl,
      shortUrl: shortUrl || webAppUrl
    };
  } catch (e) {
    return { success: false, shortUrl: '' };
  }
}

/**
 * 관리자 인증번호 실시간 검증 (설정 시트 A2셀과 실시간 비교)
 * 인증 성공 시 구글시트 URL 반환
 */
function verifyAdminPassword(inputCode) {
  try {
    const settings = readSettings_();
    const actualCode = settings.adminCode;

    if (!actualCode) {
      return {
        success: false,
        error: '관리자 인증번호가 설정되어 있지 않습니다.'
      };
    }

    if (String(inputCode || '').trim() === actualCode) {
      return {
        success: true,
        sheetUrl: SPREADSHEET_URL
      };
    } else {
      return {
        success: false,
        error: '관리자 인증번호가 일치하지 않습니다.'
      };
    }
  } catch (err) {
    return {
      success: false,
      error: '인증 확인 중 오류가 발생했습니다: ' + err.message
    };
  }
}

/**
 * 결과물 제출 처리 (링크 / 텍스트 / 첨부파일)
 * @param {Object} payload { author, title, category, type, link, description, adminCode, fileData, fileName, mimeType }
 */
function submitResult(payload) {
  try {
    if (!payload) {
      throw new Error('전달된 데이터가 없습니다.');
    }

    const author = String(payload.author || '').trim();
    const title = String(payload.title || '').trim();
    const category = String(payload.category || '').trim();
    const type = String(payload.type || 'link').trim();
    const description = String(payload.description || '').trim();
    const adminCodeInput = String(payload.adminCode || '').trim();

    if (!author) throw new Error('작성자 이름을 입력해주세요.');
    if (!title) throw new Error('결과물 제목을 입력해주세요.');
    if (!category) throw new Error('카테고리를 선택해주세요.');

    // 1. 설정 시트 실시간 조회 및 카테고리 잠금(D열 체크박스) 검증
    const settings = readSettings_();
    const matchedCat = settings.categories.find(function(c) {
      return c.name === category;
    });

    if (matchedCat && matchedCat.requiresAdmin) {
      if (!settings.adminCode) {
        throw new Error('관리자 인증이 필요한 카테고리이나, 인증번호가 설정되지 않았습니다.');
      }
      if (adminCodeInput !== settings.adminCode) {
        throw new Error('선택하신 카테고리는 관리자 인증번호가 필요합니다. 인증번호를 확인해주세요.');
      }
    }

    // 2. 결과물 유형별 처리
    let finalLink = '';
    if (type === 'link') {
      finalLink = String(payload.link || '').trim();
      if (!finalLink) throw new Error('결과물 링크(URL)를 입력해주세요.');
      if (!/^https?:\/\//i.test(finalLink)) {
        finalLink = 'https://' + finalLink;
      }
    } else if (type === 'text') {
      // 텍스트 결과물은 링크란을 비워두고 설명(본문)에 내용을 저장
      finalLink = '';
      if (!description) throw new Error('공유할 텍스트 내용을 입력해주세요.');
    } else if (type === 'file') {
      if (!payload.fileData || !payload.fileName) {
        throw new Error('업로드할 첨부파일을 선택해주세요.');
      }

      // Base64 디코딩 및 E2셀 용량 제한(MB) 검증
      const decodedBytes = Utilities.base64Decode(payload.fileData);
      const maxBytes = settings.maxFileSizeMB * 1024 * 1024;
      if (decodedBytes.length > maxBytes) {
        throw new Error('파일 용량이 제한(' + settings.maxFileSizeMB + 'MB)을 초과했습니다.');
      }

      // 구글 드라이브에 "{프로그램 타이틀}&데이터자료" 폴더 자동 생성 및 공유 권한 설정
      const folderName = settings.organization + '&데이터자료';
      const folder = getOrCreateSharedFolder_(folderName);

      // 확장자 추출 및 파일명 생성: "{작성자}_{결과물제목}.{확장자}"
      const extMatch = String(payload.fileName).match(/\.([^.]+)$/);
      const ext = extMatch ? '.' + extMatch[1] : '';
      const safeAuthor = author.replace(/[\\/:*?"<>|]/g, '_');
      const safeTitle = title.replace(/[\\/:*?"<>|]/g, '_');
      const finalFileName = safeAuthor + '_' + safeTitle + ext;

      const blob = Utilities.newBlob(decodedBytes, payload.mimeType || 'application/octet-stream', finalFileName);
      const uploadedFile = folder.createFile(blob);

      // 링크가 있는 모든 사용자가 뷰어 권한을 가질 수 있도록 설정
      uploadedFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      finalLink = uploadedFile.getUrl();
    }

    // 3. 시트명 "결과물"에 데이터 기록
    // A: 타임스탬프, B: 작성자, C: 결과물제목, D: 결과물링크, E: 카테고리, F: 설명, G: 공개여부(기본 TRUE)
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const resultSheet = getSheetByTrimmedName_(ss, SHEET_RESULTS);
    if (!resultSheet) {
      throw new Error('데이터 저장소에 접근할 수 없습니다.');
    }

    resultSheet.appendRow([
      new Date(),
      author,
      title,
      finalLink,
      category,
      description,
      true // 기본값: 공개 (관리자가 시트에서 수동 블라인드 처리 가능)
    ]);

    // 4. 최신 대시보드 데이터와 함께 성공 반환
    const updatedData = getDashboardData();
    return {
      success: true,
      message: '결과물이 성공적으로 공유되었습니다!',
      dashboardData: updatedData
    };
  } catch (err) {
    return {
      success: false,
      error: err.message
    };
  }
}

/**
 * 구글 드라이브에 지정된 이름의 폴더를 찾거나 생성하고,
 * "링크가 있는 모든 사용자 - 뷰어" 권한을 설정하여 반환
 */
function getOrCreateSharedFolder_(folderName) {
  const folders = DriveApp.getFoldersByName(folderName);
  let folder;
  if (folders.hasNext()) {
    folder = folders.next();
  } else {
    folder = DriveApp.createFolder(folderName);
  }
  // 폴더 공유 권한: 링크가 있는 모든 사용자 뷰어
  folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return folder;
}

/**
 * 웹앱 URL을 중간 광고/대기 화면 없이 바로 이동(301/302)하는 단축 URL로 변환
 * is.gd -> da.gd -> clck.ru 순으로 시도하며 PropertiesService에 캐싱
 */
function getOrCreateShortUrl_(longUrl) {
  if (!longUrl) return '';
  try {
    const props = PropertiesService.getScriptProperties();
    const cachedLong = props.getProperty('CACHED_LONG_URL_V2');
    const cachedShort = props.getProperty('CACHED_SHORT_URL_V2');

    if (cachedLong === longUrl && cachedShort && cachedShort.indexOf('tinyurl.com') === -1) {
      return cachedShort;
    }

    const encoded = encodeURIComponent(longUrl);
    const providers = [
      'https://is.gd/create.php?format=simple&url=' + encoded,
      'https://da.gd/s?url=' + encoded,
      'https://clck.ru/--?url=' + encoded
    ];

    for (let i = 0; i < providers.length; i++) {
      try {
        const response = UrlFetchApp.fetch(providers[i], {
          muteHttpExceptions: true,
          followRedirects: true
        });
        if (response.getResponseCode() === 200) {
          const shortUrl = response.getContentText().trim();
          if (/^https?:\/\//i.test(shortUrl) && shortUrl.indexOf(' ') === -1) {
            props.setProperty('CACHED_LONG_URL_V2', longUrl);
            props.setProperty('CACHED_SHORT_URL_V2', shortUrl);
            return shortUrl;
          }
        }
      } catch (innerErr) {
        // 다음 단축 URL 서비스로 자동 폴백
      }
    }
    return longUrl;
  } catch (e) {
    return longUrl;
  }
}
