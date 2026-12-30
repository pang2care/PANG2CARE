/*
  index.html(고객 홈페이지)과 admin.html(관리자 달력)이 함께 사용하는
  구글 시트(Apps Script 웹앱) 연동 함수 모음입니다.
  sheet-config.js 에서 정의한 SHEET_API_URL 을 사용합니다.
*/

const TIME_SLOTS = ["09:00","10:00","11:00","12:00","13:00","14:00","15:00","16:00"];
const PERIOD_LIMIT = { "오전": 1, "오후": 2 };
function bookingPeriod(time){
    return parseInt(time, 10) < 12 ? "오전" : "오후";
}
function dayCapacity(rows, date, excludeId){
    const counts = { "오전": 0, "오후": 0 };
    const booked = new Set();
    for(const r of rows){
        if(r.date !== date || r.status === "cancelled" || (excludeId && r.id === excludeId)) continue;
        counts[bookingPeriod(r.time)]++;
        booked.add(r.time);
    }
    const full = p => counts[p] >= PERIOD_LIMIT[p];
    return {counts, booked, full, closed: t => booked.has(t) || full(bookingPeriod(t))};
}

function escapeHtml(value){
    return String(value == null ? "" : value)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
}

const STATUS_LABEL = {
    pending: "예약대기",
    confirmed: "예약확정",
    work: "작업중",
    completed: "작업완료",
    cancel_requested: "취소요청",
    cancelled: "취소완료"
};

const STATUS_COLOR = {
    pending: "#f2ad35",
    confirmed: "#087f8c",
    work: "#1b9c68",
    completed: "#1677d2",
    cancel_requested: "#e07b39",
    cancelled: "#999999"
};

async function apiList(params){
    const query = new URLSearchParams();
    if(params && params.fresh) query.set("_", Date.now());
    if(params && params.phone) query.set("phone", params.phone);
    if(params && params.adminKey) query.set("adminKey", params.adminKey);
    const qs = query.toString();

    const res = await fetch(SHEET_API_URL + (qs ? ("?" + qs) : ""), { method: "GET" });
    const json = await res.json();
    if(!json.ok) throw new Error(json.error || "예약 목록을 불러오지 못했습니다.");
    return json.reservations;
}

/* 예약자가 입력한 이름/주소/메모 등을 화면에 그대로 꽂아 넣으면 악성 스크립트가 실행될 수 있어
   (저장형 XSS), innerHTML에 넣기 전에는 반드시 이 함수로 이스케이프합니다. */
function escapeHtml(value){
    return String(value == null ? "" : value)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
}

async function apiCreate(data, adminKey){
    const res = await fetch(SHEET_API_URL, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify({ action: "create", data, adminKey })
    });
    const json = await res.json();
    if(!json.ok) throw Object.assign(new Error(json.error || "예약 등록에 실패했습니다."), {code:json.code});
    return json.id;
}

async function apiUpdate(id, patch, adminKey){
    const res = await fetch(SHEET_API_URL, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify({ action: "update", id, patch, adminKey: adminKey || "" })
    });
    const json = await res.json();
    if(!json.ok) throw new Error(json.error || "예약 수정에 실패했습니다.");
    return json;
}

async function apiDelete(id, adminKey){
    const res = await fetch(SHEET_API_URL, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify({ action: "delete", id, adminKey: adminKey || "" })
    });
    const json = await res.json();
    if(!json.ok) throw new Error(json.error || "예약 삭제에 실패했습니다.");
    return json;
}

/* 관리자가 admin.html "후기 등록"에서 직접 추가하는 고객 후기.
   index.html에는 로그인 없이도 보여야 해서 조회는 인증 없이 열어두고,
   등록/삭제만 adminKey로 보호합니다. */
async function apiListReviews(){
    const res = await fetch(SHEET_API_URL + "?resource=reviews", { method: "GET" });
    const json = await res.json();
    if(!json.ok) throw new Error(json.error || "후기 목록을 불러오지 못했습니다.");
    return json.reviews;
}

async function apiCreateReview(data){
    const res = await fetch(SHEET_API_URL, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify({ action: "createReview", data })
    });
    const json = await res.json();
    if(!json.ok) throw new Error(json.error || "후기 등록에 실패했습니다.");
    return json.id;
}

async function apiDeleteReview(id, adminKey){
    const res = await fetch(SHEET_API_URL, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify({ action: "deleteReview", id, adminKey: adminKey || "" })
    });
    const json = await res.json();
    if(!json.ok) throw new Error(json.error || "후기 삭제에 실패했습니다.");
    return json;
}

/* 관리자가 "가격표 관리"에서 바꾼 가격이 있는지 조회합니다. (로그인 불필요) */
async function apiGetPrices(){
    const res = await fetch(SHEET_API_URL + "?action=getPrices", { method: "GET" });
    const json = await res.json();
    if(!json.ok) throw new Error(json.error || "가격 정보를 불러오지 못했습니다.");
    return json.prices;
}

async function apiUpdatePrices(prices, adminKey){
    const res = await fetch(SHEET_API_URL, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify({ action: "updatePrices", prices, adminKey: adminKey || "" })
    });
    const json = await res.json();
    if(!json.ok) throw new Error(json.error || "가격 저장에 실패했습니다.");
    return json.prices;
}

/* 관리자가 "홈페이지 사진 관리"에서 바꾼 사진이 있는지 조회합니다. (로그인 불필요) */
async function apiGetSiteImages(){
    const res = await fetch(SHEET_API_URL + "?action=getSiteImages", { method: "GET" });
    const json = await res.json();
    if(!json.ok) throw new Error(json.error || "이미지 정보를 불러오지 못했습니다.");
    return json.images;
}

/* imageBase64: 데이터URL에서 "data:image/jpeg;base64," 부분을 뺀 순수 base64 문자열 */
async function apiUploadSiteImage(key, imageBase64, mimeType, adminKey){
    const res = await fetch(SHEET_API_URL, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify({ action: "uploadSiteImage", key, imageBase64, mimeType, adminKey: adminKey || "" })
    });
    const json = await res.json();
    if(!json.ok) throw new Error(json.error || "이미지 업로드에 실패했습니다.");
    return json.url;
}

/* 관리자가 "작업현황 사진 업로드"에서 자유롭게 추가한 작업현황 사진 목록.
   index.html에서도 로그인 없이 불러와 보여줘야 해서 조회는 인증 없이 열어두고,
   등록/삭제만 adminKey로 보호합니다. */
async function apiListGalleryPhotos(){
    const res = await fetch(SHEET_API_URL + "?resource=galleryPhotos", { method: "GET" });
    const json = await res.json();
    if(!json.ok) throw new Error(json.error || "작업현황 사진을 불러오지 못했습니다.");
    return json.photos;
}

/* imageBase64: 데이터URL에서 "data:image/jpeg;base64," 부분을 뺀 순수 base64 문자열 */
async function apiUploadGalleryPhoto(imageBase64, mimeType, adminKey){
    const res = await fetch(SHEET_API_URL, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify({ action: "uploadGalleryPhoto", imageBase64, mimeType, adminKey: adminKey || "" })
    });
    const json = await res.json();
    if(!json.ok) throw new Error(json.error || "사진 업로드에 실패했습니다.");
    return json;
}

async function apiDeleteGalleryPhoto(id, adminKey){
    const res = await fetch(SHEET_API_URL, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify({ action: "deleteGalleryPhoto", id, adminKey: adminKey || "" })
    });
    const json = await res.json();
    if(!json.ok) throw new Error(json.error || "사진 삭제에 실패했습니다.");
    return json;
}
