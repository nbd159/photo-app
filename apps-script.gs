/**
 * 현장 사진분류 앱 → 구글 드라이브 업로드
 * 붙여넣는 곳: script.google.com → 새 프로젝트 → Code.gs
 * 내 드라이브의 「사진분류APP」 폴더 안, 시설물 이름 폴더에 사진을 저장합니다.
 */
const ROOT_FOLDER_NAME = '사진분류APP';

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const root = getRoot_();

    if (d.action === 'ping') return out_({ ok: true, root: root.getName() });

    if (d.action === 'upload') {
      const folder = getSub_(root, d.facility);
      // 같은 이름이 이미 있으면(재전송) 새로 만들지 않음
      const dup = folder.getFilesByName(d.name);
      if (dup.hasNext()) return out_({ ok: true, id: dup.next().getId(), dup: true });

      const blob = Utilities.newBlob(Utilities.base64Decode(d.data), 'image/jpeg', d.name);
      const file = folder.createFile(blob);
      if (d.memo) file.setDescription(d.memo);
      return out_({ ok: true, id: file.getId() });
    }
    return out_({ ok: false, error: '알 수 없는 요청' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doGet() {
  return out_({ ok: true, msg: '사진분류 업로드 서버 동작 중' });
}

function getRoot_() {
  const it = DriveApp.getRootFolder().getFoldersByName(ROOT_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.getRootFolder().createFolder(ROOT_FOLDER_NAME);
}

function getSub_(root, name) {
  const safe = String(name || '미분류').replace(/[\/\\]/g, '_');
  const it = root.getFoldersByName(safe);
  return it.hasNext() ? it.next() : root.createFolder(safe);
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
