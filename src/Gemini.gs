/***** GEMINI – trích xuất câu tiếng Việt thành record thu–chi *****/

/**
 * Tạo prompt gửi cho Gemini để trích xuất:
 *   - date, category, type (thu/chi), amount, source, note, user
 *   - Mô tả chi tiết luật tiếng Việt (thu/chi, vay/cho vay…)
 */
function buildExtractionPrompt(message, user) {
  return ''
    + 'Bạn là bộ trích xuất dữ liệu thu-chi cho người Việt. '
    + 'Chỉ trả về duy nhất 1 object JSON hợp lệ với schema:\n'
    + '{"date":"YYYY-MM-DD","category":"string","type":"thu|chi","amount":number,'
    + '"source":"string|null","note":"string|null","user":"string|null"}\n'

    + '\nQuy tắc chung:'
    + '\n- Ngày: hiểu các từ như "hôm nay", "hôm qua", "tuần này", "tháng này"... theo múi giờ Asia/Ho_Chi_Minh.'
    + '\n- Tiền Việt Nam: "k" = 1,000; "tr" hoặc "triệu" = 1,000,000.'
    + '\n  Ví dụ: "200k" = 200000, "1.5tr" = 1500000, "3 triệu" = 3000000.'
    + '\n- Chỉ trả đúng JSON, không trả markdown, không thêm giải thích bên ngoài JSON.'

    + '\n\nCách xác định "type" (thu / chi):'
    + '\n1) type = "thu" (tiền VÀO tài khoản của user) nếu câu có ý NGƯỜI DÙNG NHẬN TIỀN, ví dụ:'
    + '\n   - "lấy 10tr từ khách", "thu lại 5tr", "thu tiền", "thu phí", "thu nợ".'
    + '\n   - "nhận được", "nhận tiền", "nhận lương", "nhận lại", "được chuyển khoản".'
    + '\n   - "[khách / công ty A] chuyển khoản cho mình", "khách trả tiền", "khách gửi tiền".'
    + '\n   - Ngữ cảnh vay: "vay ngân hàng 50tr", "mượn thêm 20tr từ anh B" → user NHẬN tiền vay → type = "thu".'

    + '\n2) type = "chi" (tiền RA khỏi tài khoản của user) nếu câu có ý NGƯỜI DÙNG TRẢ / BỎ TIỀN RA, ví dụ:'
    + '\n   - "chi", "chi tiền", "mua", "mua hàng", "mua vật tư", "bỏ tiền ra", "bỏ ra", "đầu tư".'
    + '\n   - "thanh toán", "trả tiền", "trả nợ", "trả góp", "đóng tiền", "nộp tiền", "hoàn tiền cho khách".'
    + '\n   - "chuyển khoản cho A", "ck cho B", "gửi tiền cho C" → tiền đi ra khỏi tài khoản user → type = "chi".'
    + '\n   - Ngữ cảnh vay:'
    + '\n       + "cho khách A vay 50tr", "khách A vay bên mình 50tr" → user BỎ TIỀN RA → type = "chi".'
    + '\n       + "trả nợ ngân hàng 5tr", "thanh toán bớt tiền vay" → user TRẢ NỢ → type = "chi".'

    + '\n3) Nếu không chắc chắn:'
    + '\n   - Nếu chủ thể chính là user và user nhận tiền → type = "thu".'
    + '\n   - Nếu chủ thể chính là user và user trả/bỏ tiền ra → type = "chi".'
    + '\n   - Tránh để sai ngược chiều dòng tiền.'

    + '\n\nYêu cầu cho các trường khác:'
    + '\n- "category": tóm tắt nhóm thu/chi bằng tiếng Việt ngắn gọn, ví dụ: "Lương", "Văn phòng phẩm",'
    + '\n  "Marketing", "Vay", "Trả nợ", "Doanh thu", "Khoản vay cho khách"...'
    + '\n- "source": nếu thấy nhắc nguồn tiền (tiền mặt, chuyển khoản, tên ngân hàng, ví, tên người/đối tác) thì ghi;'
    + '\n  nếu không rõ thì để null.'
    + '\n- "note": có thể chép lại câu gốc, hoặc tóm tắt chi tiết hơn (không dài dòng).'
    + '\n- "user": điền username nếu biết (ví dụ tham số user), nếu không thì để null.'

    + '\n\nChỉ trả về đúng 1 object JSON theo schema trên, KHÔNG có text nào khác.'
    + '\n\nCâu gốc: "' + message + '", user="' + (user || '') + '"';
}


/**
 * Gọi trực tiếp API Gemini 1 model cụ thể.
 * Trả về object JS đã parse từ JSON Gemini trả về.
 */
function _geminiCallRaw_(model, message, user) {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) {
    throw new Error('Chưa thiết lập GEMINI_API_KEY trong Script Properties.');
  }

  const url = 'https://generativelanguage.googleapis.com/v1/models/'
    + model + ':generateContent?key=' + encodeURIComponent(key);

  const req = {
    contents: [
      {
        role: 'user',
        parts: [{ text: buildExtractionPrompt(message, user) }]
      }
    ],
    generationConfig: {
      temperature: 0.15  // hơi thấp để giảm nói linh tinh
    }
  };

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(req),
    headers: {
      'x-goog-api-key': key
    },
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  const body = res.getContentText();

  if (code !== 200) {
    throw new Error('[Gemini ' + code + '] ' + body);
  }

  const data = JSON.parse(body);
  let text = data && data.candidates && data.candidates[0]
    && data.candidates[0].content
    && data.candidates[0].content.parts
    && data.candidates[0].content.parts[0]
    && data.candidates[0].content.parts[0].text;

  if (!text) {
    text = '{}';
  }

  // Làm sạch text để parse JSON an toàn
  text = String(text)
    .trim()
    .replace(/^```(?:json)?\s*/i, '')   // bỏ ```json
    .replace(/```$/i, '')               // bỏ ``` kết thúc
    .trim()
    .replace(/[“”]/g, '"')              // ngoặc kép smart -> "
    .replace(/[‘’]/g, "'");             // ngoặc đơn smart -> '

  let jsonStr = text;

  // Nếu Gemini trả thêm text rác ngoài JSON, cắt từ { ... } đầu tiên
  if (!/^\s*\{[\s\S]*\}\s*$/.test(jsonStr)) {
    const a = text.indexOf('{');
    const b = text.lastIndexOf('}');
    if (a !== -1 && b !== -1 && b > a) {
      jsonStr = text.slice(a, b + 1);
    }
  }

  return JSON.parse(jsonStr);
}


/**
 * Hàm public: dùng ở Code/Data
 * - Thử lần lượt 2 model: gemini-2.5-flash, gemini-2.5-pro
 * - Nếu bị lỗi 429/503/UNAVAILABLE thì chờ 700ms rồi thử model tiếp theo.
 * - Nếu model cuối vẫn lỗi thì ném lỗi ra ngoài.
 */
function callGeminiExtract(message, user) {
  const models = ['gemini-2.5-flash', 'gemini-2.5-pro'];

  for (var i = 0; i < models.length; i++) {
    var m = models[i];
    try {
      return _geminiCallRaw_(m, message, user);
    } catch (e) {
      var s = String(e);
      if (s.includes('429') || s.includes('503') || s.includes('UNAVAILABLE')) {
        Utilities.sleep(700);
        continue;
      }
      if (i === models.length - 1) {
        throw e;
      }
    }
  }

  throw new Error('Gemini đang bận, thử lại nhé.');
}
