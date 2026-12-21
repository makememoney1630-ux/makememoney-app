
// ========================================
// MakeMeMoney - Google Apps Script to GitHub
// ========================================

function syncToGitHub() {
  const token = PropertiesService
    .getScriptProperties()
    .getProperty('GITHUB_TOKEN');

  if (!token) {
    throw new Error('ไม่พบ GITHUB_TOKEN ใน Script Properties');
  }

  const scriptId = ScriptApp.getScriptId();
  const repo = 'makememoney1630-ux/makememoney-app';
  const folder = 'apps-script-sync';
  const branch = 'main';

  // 1. อ่านไฟล์ทั้งหมดจาก Google Apps Script
  const googleUrl =
    'https://script.googleapis.com/v1/projects/' +
    encodeURIComponent(scriptId) + '/content';

  const googleResponse = UrlFetchApp.fetch(googleUrl, {
    method: 'get',
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken()
    },
    muteHttpExceptions: true
  });

  if (googleResponse.getResponseCode() !== 200) {
    throw new Error(
      'อ่านไฟล์จาก Google Apps Script ไม่สำเร็จ: ' +
      googleResponse.getContentText()
    );
  }

  const project = JSON.parse(googleResponse.getContentText());

  const extensions = {
    SERVER_JS: '.gs',
    HTML: '.html',
    JSON: '.json'
  };

  // 2. ส่งไฟล์ทีละไฟล์ไปยัง GitHub
  project.files.forEach(function(file) {
    const extension = extensions[file.type];

    if (!extension) {
      throw new Error('ไม่รองรับไฟล์ประเภท: ' + file.type);
    }

    const fileName = file.name === 'appsscript'
      ? 'appsscript.json'
      : file.name + extension;

    const path = folder + '/' + fileName;

    const encodedPath = path
      .split('/')
      .map(encodeURIComponent)
      .join('/');

    const githubUrl =
      'https://api.github.com/repos/' +
      repo + '/contents/' + encodedPath;

    const headers = {
      Authorization: 'Bearer ' + token,
      Accept: 'application/vnd.github+json',
      'X-GitHub-Api-Version': '2022-11-28'
    };

    // 3. ตรวจสอบไฟล์เดิมบน GitHub
    const oldResponse = UrlFetchApp.fetch(
      githubUrl + '?ref=' + encodeURIComponent(branch),
      {
        method: 'get',
        headers: headers,
        muteHttpExceptions: true
      }
    );

    const oldStatus = oldResponse.getResponseCode();
    let oldSha = null;

    if (oldStatus === 200) {
      const oldFile = JSON.parse(
        oldResponse.getContentText()
      );

      oldSha = oldFile.sha;

      const oldContent = Utilities.newBlob(
        Utilities.base64Decode(
          oldFile.content.replace(/\s/g, '')
        )
      ).getDataAsString('UTF-8');

      // ถ้าเนื้อหาเหมือนเดิม ไม่ต้องสร้าง Commit ใหม่
      if (oldContent === file.source) {
        Logger.log('ไม่มีการเปลี่ยนแปลง: ' + fileName);
        return;
      }

    } else if (oldStatus !== 404) {
      throw new Error(
        'ตรวจสอบไฟล์ GitHub ไม่สำเร็จ: ' +
        fileName + ' / ' + oldResponse.getContentText()
      );
    }

    // 4. เตรียมเนื้อหาไฟล์เป็น Base64
    const base64Content = Utilities.base64Encode(
      Utilities.newBlob(file.source, 'text/plain').getBytes()
    );

    const payload = {
      message: 'Auto sync Apps Script: ' + fileName,
      content: base64Content,
      branch: branch
    };

    // หากไฟล์มีอยู่แล้ว ต้องส่ง SHA เพื่ออัปเดต
    if (oldSha) {
      payload.sha = oldSha;
    }

    const uploadResponse = UrlFetchApp.fetch(githubUrl, {
      method: 'put',
      contentType: 'application/json',
      headers: headers,
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const uploadStatus = uploadResponse.getResponseCode();

    if (uploadStatus !== 200 && uploadStatus !== 201) {
      throw new Error(
        'อัปโหลดไฟล์ไม่สำเร็จ: ' +
        fileName + ' / ' + uploadResponse.getContentText()
      );
    }

    Logger.log('ซิงก์สำเร็จ: ' + fileName);
  });

  Logger.log('ซิงก์ไฟล์ทั้งหมดเสร็จเรียบร้อย');
}
