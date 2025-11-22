/***** USER SHEET (ĐĂNG KÝ / ĐĂNG NHẬP) *****/
// Dùng lại _ss() và SHEETS.REF_USER từ Code.gs

function _userSheet_(){
  const ss = _ss();
  let sh = ss.getSheetByName(SHEETS.REF_USER);
  if (!sh) {
    sh = ss.insertSheet(SHEETS.REF_USER);
  }

  // Nếu hàng header trống thì tạo layout:
  // Email | PassHash | Salt | Name | Role | CreatedAt | Status
  const headerRange = sh.getRange(1, 1, 1, Math.max(7, sh.getLastColumn() || 7));
  let headers = headerRange.getValues()[0];
  const allEmpty = headers.every(v => String(v).trim() === '');
  if (allEmpty) {
    headers = ['Email','PassHash','Salt','Name','Role','CreatedAt','Status'];
    headerRange.setValues([headers]);
  }
  return sh;
}

function _getUserHeaderIndexes_(){
  const sh = _userSheet_();
  const headers = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0]
    .map(h => String(h).trim());
  const norm = h => String(h).trim().toLowerCase();

  const emailCol   = headers.findIndex(h => norm(h)==='email');
  const passCol    = headers.findIndex(h => norm(h)==='passhash' || norm(h)==='password');
  const saltCol    = headers.findIndex(h => norm(h)==='salt');
  const nameCol    = headers.findIndex(h => norm(h)==='name' || norm(h)==='fullname');
  const roleCol    = headers.findIndex(h => norm(h)==='role');
  const createdCol = headers.findIndex(h => norm(h)==='createdat');
  const statusCol  = headers.findIndex(h => norm(h)==='status');

  return { sh, headers, emailCol, passCol, saltCol, nameCol, roleCol, createdCol, statusCol };
}

function registerUser(name, email, password){
  name = String(name||'').trim();
  email = String(email||'').trim().toLowerCase();
  password = String(password||'').trim();

  if(!name || !email || !password){
    return {ok:false, message:'Vui lòng nhập đầy đủ Họ tên, Tài khoản (email) và Mật khẩu.'};
  }

  const { sh, headers, emailCol, passCol, nameCol, roleCol, createdCol, statusCol } = _getUserHeaderIndexes_();
  if (emailCol < 0 || passCol < 0) {
    throw new Error('Không tìm thấy cột Email / PassHash trong sheet Users.');
  }

  const last = sh.getLastRow();
  if (last > 1) {
    const emailRange = sh.getRange(2, emailCol+1, last-1, 1)
      .getValues()
      .flat()
      .map(v => String(v).trim().toLowerCase());
    if (emailRange.includes(email)) {
      return {ok:false, message:'Tài khoản (email) đã tồn tại, vui lòng chọn email khác.'};
    }
  }

  // Ghi đúng cột
  const row = new Array(headers.length).fill('');
  row[emailCol] = email;
  row[passCol]  = password;              // demo: chưa hash
  if (nameCol   >= 0) row[nameCol]   = name;
  if (roleCol   >= 0) row[roleCol]   = 'user';
  if (createdCol>= 0) row[createdCol]= new Date();
  if (statusCol >= 0) row[statusCol] = 'active';

  sh.appendRow(row);

  return {
    ok:true,
    message:'Đăng ký thành công! Bạn có thể đăng nhập ngay.',
    user:{ name, username: email }
  };
}

function loginUser(email, password){
  email = String(email||'').trim().toLowerCase();
  password = String(password||'').trim();

  if(!email || !password){
    return {ok:false, message:'Vui lòng nhập Tài khoản (email) và Mật khẩu.'};
  }

  const { sh, emailCol, passCol, nameCol, statusCol } = _getUserHeaderIndexes_();
  if (emailCol < 0 || passCol < 0) {
    throw new Error('Không tìm thấy cột Email / PassHash trong sheet Users.');
  }

  const last = sh.getLastRow();
  if (last <= 1){
    return {ok:false, message:'Chưa có tài khoản nào, vui lòng đăng ký trước.'};
  }

  const data = sh.getRange(2,1,last-1,sh.getLastColumn()).getValues();
  for (const row of data){
    const rowEmail = String(row[emailCol] || '').trim().toLowerCase();
    const rowPass  = String(row[passCol]  || '').trim();
    const rowName  = nameCol >= 0 ? String(row[nameCol] || '').trim() : '';
    const rowStatus= statusCol >= 0 ? String(row[statusCol]||'').trim().toLowerCase() : 'active';

    if (rowEmail === email && rowPass === password) {
      if (rowStatus && rowStatus === 'blocked') {
        return {ok:false, message:'Tài khoản đã bị khóa.'};
      }
      return {
        ok:true,
        message:'Đăng nhập thành công!',
        user:{ name: rowName || email, username: email }
      };
    }
  }

  return {ok:false, message:'Sai tài khoản hoặc mật khẩu.'};
}
