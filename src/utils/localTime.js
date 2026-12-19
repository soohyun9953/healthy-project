// ─────────────────────────────────────────────────────────────────────────────
// 현지 시간 보정
//  - JSZip은 압축 파일 안 각 파일의 수정 시간을 UTC 기준으로 기록해, 압축을 풀면
//    한국 시간보다 9시간 이르게 보임 → 새로 넣는 파일·폴더의 시간을 현지 시각으로 기록
//  - toISOString()은 UTC 날짜라 오전 9시 전에는 파일명 날짜가 하루 전으로 나옴 → 현지 날짜 사용
// ─────────────────────────────────────────────────────────────────────────────

const pad = (n) => String(n).padStart(2, '0');

// 현지 날짜 'YYYY-MM-DD' (sep으로 구분자 변경 가능)
export function localDateStr(d = new Date(), sep = '-') {
    return [d.getFullYear(), pad(d.getMonth() + 1), pad(d.getDate())].join(sep);
}

// JSZip은 날짜의 UTC 구성요소로 기록하므로, 현지 시각만큼 옮긴 Date를 넘기면 현지 시각으로 기록됨
export function zipLocalDate(d = new Date()) {
    return new Date(d.getTime() - d.getTimezoneOffset() * 60000);
}

// JSZip 시간 보정 (첫 화면 용량을 줄이려고 JSZip은 백그라운드로 불러와 적용 — 압축 기능은 사용자가 파일을 넣은 뒤 쓰이므로 충분히 앞섬)
export function patchJSZip(JSZip) {
    if (!JSZip.prototype.__localTimePatched) {
        const origFile = JSZip.prototype.file;
        JSZip.prototype.file = function (name, data, o) {
            // 쓰기 호출(name, data)만 보정. 읽기(name)·정규식 검색은 그대로
            if (arguments.length >= 2 && typeof name === 'string' && data !== undefined) {
                const opts = { ...(o || {}) };
                if (!opts.date) opts.date = zipLocalDate();
                return origFile.call(this, name, data, opts);
            }
            return origFile.apply(this, arguments);
        };
        const origFolder = JSZip.prototype.folder;
        JSZip.prototype.folder = function (arg) {
            const isNew = typeof arg === 'string' && !this.files[(this.root || '') + arg.replace(/\/?$/, '/')];
            const res = origFolder.apply(this, arguments);
            if (isNew && res && this.files[res.root]) this.files[res.root].date = zipLocalDate();
            return res;
        };
        JSZip.prototype.__localTimePatched = true;
    }
    return JSZip;
}
export const jszipReady = import('jszip').then(m => patchJSZip(m.default || m));
