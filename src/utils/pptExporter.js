import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';
import { saveAs } from 'file-saver';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';

/**
 * 산출물 출력 파일명 생성:
 * - 파일명 앞의 "수정_" / "단어수정_" 접두어를 제거하고,
 * - 뒷부분에 버전 정보(v0.5, V1.2, v0.93(CD), v1.0_최종 등)가 있으면 마지막 숫자를 +1 증가시키며,
 * - 버전 정보가 없으면 확장자 앞에 "_v0.1"을 추가합니다.
 */
export function buildNextVersionFileName(originalName) {
    if (!originalName) return '산출물_v0.1.pptx';
    const cleaned = String(originalName).replace(/^(?:단어수정|수정)[_\s-]+/, '');
    const lastDot = cleaned.lastIndexOf('.');
    const base = lastDot > 0 ? cleaned.slice(0, lastDot) : cleaned;
    const ext = lastDot > 0 ? cleaned.slice(lastDot) : '';

    const versionRe = /(^|[^a-zA-Z0-9])([vV]\.?)(\d+(?:\.\d+)*)(?=[^a-zA-Z0-9]*$|[_\-\s(（\[].*$)/g;
    let lastMatch = null;
    let m;
    while ((m = versionRe.exec(base)) !== null) {
        lastMatch = m;
    }

    if (lastMatch) {
        const leading = lastMatch[1];
        const vChar = lastMatch[2];
        const verStr = lastMatch[3];
        const parts = verStr.split('.');
        const lastPart = parts[parts.length - 1];
        const nextNum = parseInt(lastPart, 10) + 1;
        const nextPart = (lastPart.length > 1 && lastPart.startsWith('0'))
            ? String(nextNum).padStart(lastPart.length, '0')
            : String(nextNum);
        parts[parts.length - 1] = nextPart;
        const replaced = `${leading}${vChar}${parts.join('.')}`;
        const newBase = base.slice(0, lastMatch.index) + replaced + base.slice(lastMatch.index + lastMatch[0].length);
        return `${newBase}${ext}`;
    }

    return `${base}_v0.1${ext}`;
}

/**
 * 사용자가 저장할 위치와 파일명을 선택할 수 있도록 다이얼로그를 띄워 저장합니다.
 * File System Access API를 지원하지 않는 브라우저에서는 기본 다운로드 방식으로 동작합니다.
 */
export async function saveFileWithLocationPicker(blob, defaultFileName) {
    if ('showSaveFilePicker' in window) {
        try {
            // defaultFileName의 확장자 분석하여 적절한 파일 타입 및 확장자 필터 지정
            const ext = defaultFileName.split('.').pop().toLowerCase();
            let types = [];
            
            if (ext === 'hwpx') {
                types = [{
                    description: 'Hancom HWPX Document',
                    accept: { 'application/x-hwp-hwpx': ['.hwpx'] },
                }];
            } else if (ext === 'zip') {
                types = [{
                    description: 'ZIP Archive',
                    accept: { 'application/zip': ['.zip'] },
                }];
            } else {
                types = [{
                    description: 'PowerPoint Presentation',
                    accept: { 'application/vnd.openxmlformats-officedocument.presentationml.presentation': ['.pptx'] },
                }];
            }

            const handle = await window.showSaveFilePicker({
                suggestedName: defaultFileName,
                startIn: 'downloads',
                types: types,
            });
            const writable = await handle.createWritable();
            await writable.write(blob);
            await writable.close();
            return true;
        } catch (err) {
            if (err.name === 'AbortError') {
                return false;
            }
            console.error('File System Access API 에러, 기본 다운로드 방식으로 전환합니다.', err);
        }
    }
    // Fallback
    saveAs(blob, defaultFileName);
    return true;
}

/**
 * 엑셀 파일을 읽어서 JSON 배열로 변환합니다.
 */
export async function parseExcelData(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const firstSheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[firstSheetName];
                const jsonData = XLSX.utils.sheet_to_json(worksheet);
                resolve(jsonData);
            } catch (error) {
                reject(error);
            }
        };
        reader.onerror = (error) => reject(error);
        reader.readAsArrayBuffer(file);
    });
}

/**
 * 템플릿의 slide1.xml을 분석하여 최대 인덱스(chunkSize)를 감지합니다.
 */
function detectTemplateChunkSize(zip) {
    const slide1Xml = zip.file('ppt/slides/slide1.xml')?.asText();
    if (!slide1Xml) return 1;
    
    let maxIdx = 1;
    const tagMatchRegex = /{([^{}]+?)_(\d+)}/g;
    let match;
    while ((match = tagMatchRegex.exec(slide1Xml)) !== null) {
        const idx = parseInt(match[2]);
        if (!isNaN(idx) && idx > maxIdx) maxIdx = idx;
    }
    return maxIdx;
}

/**
 * [V15] 정밀 문자열 패칭 방식 (Precision String Patching)
 * 브라우저 DOMParser의 네임스페이스 오염을 피하기 위해 원본 문자열을 직접 편집합니다.
 */
function duplicateSlides(zip, count, chunkSize) {
    if (count <= 1) {
        // 1번만 있더라도 1번 슬라이드 태그는 고쳐줘야 함
        let sld1 = zip.file('ppt/slides/slide1.xml').asText();
        sld1 = sld1.replace(/{([^{}]+?)(?:_(\d+))?}/g, (match, key, rowInSlide) => {
            const rowIdxInRange = rowInSlide ? parseInt(rowInSlide) : 1;
            return `{${key}_${rowIdxInRange}}`;
        });
        zip.file('ppt/slides/slide1.xml', sld1);
        return;
    }

    // 1. 원본 소스 획득 및 1번 외 기존 슬라이드 파일 물리 삭제
    const presXml = zip.file('ppt/presentation.xml').asText();
    const ctXml = zip.file('[Content_Types].xml').asText();
    const presRelsXml = zip.file('ppt/_rels/presentation.xml.rels').asText();
    const sld1Xml = zip.file('ppt/slides/slide1.xml').asText();
    const sld1RelsXml = zip.file('ppt/slides/_rels/slide1.xml.rels')?.asText();

    const allFiles = Object.keys(zip.files);
    allFiles.forEach(fileName => {
        if (fileName.toLowerCase().startsWith('ppt/slides/slide') && !fileName.toLowerCase().includes('slide1.xml')) {
            zip.remove(fileName);
        }
        if (fileName.toLowerCase().startsWith('ppt/slides/_rels/slide') && !fileName.toLowerCase().includes('slide1.xml.rels')) {
            zip.remove(fileName);
        }
    });

    // 2. ID 분석 (문자열 기반)
    let maxRidNum = 0;
    const ridMatches = presRelsXml.matchAll(/Id="rId(\d+)"/g);
    for (const m of ridMatches) {
        const n = parseInt(m[1]);
        if (n > maxRidNum) maxRidNum = n;
    }

    let maxSldIdNum = 255;
    // 💡 정밀 패치: 다른 무관한 ID 매칭을 피하기 위해 실제 슬라이드 ID 태그(<p:sldId>) 내의 id만 한정 추출
    const sldIdMatches = presXml.matchAll(/<p:sldId[^>]*\bid="(\d+)"/gi);
    for (const m of sldIdMatches) {
        const n = parseInt(m[1]);
        if (n >= 256 && n > maxSldIdNum) maxSldIdNum = n;
    }

    // 2-2. 원래 slide1.xml을 가리키는 Relationship의 rId와 Target 추출 (Type 기준 검색으로 대소문자/경로 스타일 편차 완벽 우회)
    const slide1RelMatch = presRelsXml.match(/<Relationship [^>]*Id="([^"]+)"[^>]*Type="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships\/slide"[^>]*Target="([^"]*)"[^>]*\/>/i);
    const slide1RId = slide1RelMatch ? slide1RelMatch[1] : "rId2";

    // 2-3. 원래 slide1.xml의 sldIdLst 내 p:sldId 엘리먼트 추출
    let slide1SldIdTag = "";
    const sldIdLstMatch = presXml.match(/<p:sldIdLst>([\s\S]*?)<\/p:sldIdLst>/);
    if (slide1RId && sldIdLstMatch) {
        const sldIdRegex = new RegExp(`<p:sldId [^>]*r:id="${slide1RId}"[^>]*\\/>`, 'i');
        const sldIdMatch = sldIdLstMatch[1].match(sldIdRegex);
        if (sldIdMatch) {
            slide1SldIdTag = sldIdMatch[0];
        }
    }
    if (!slide1SldIdTag && sldIdLstMatch) {
        slide1SldIdTag = sldIdLstMatch[1].match(/<p:sldId[^>]+>/)?.[0] || `<p:sldId id="256" r:id="${slide1RId}"/>`;
    }

    // 3. 1번 슬라이드 태그 정규화
    const sld1Fixed = sld1Xml.replace(/{([^{}]+?)(?:_(\d+))?}/g, (match, key, rowInSlide) => {
        const rowIdxInRange = rowInSlide ? parseInt(rowInSlide) : 1;
        return `{${key}_${rowIdxInRange}}`;
    });
    zip.file('ppt/slides/slide1.xml', sld1Fixed);

    // 4. 새 슬라이드 데이터 조립
    let newSldIdEntries = "";
    let newContentTypeEntries = "";
    let newRelEntries = "";

    for (let i = 2; i <= count; i++) {
        const rId = `rId${maxRidNum + (i - 1)}`;
        const sldId = maxSldIdNum + (i - 1);
        const slideFileName = `slide${i}.xml`;
        const slidePath = `ppt/slides/${slideFileName}`;

        // Metadata entries
        newSldIdEntries += `<p:sldId id="${sldId}" r:id="${rId}"/>`;
        newContentTypeEntries += `<Override PartName="/${slidePath}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
        newRelEntries += `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/${slideFileName}"/>`;

        // Slide Content (변환)
        let slideNStr = sld1Xml.replace(/{([^{}]+?)(?:_(\d+))?}/g, (match, key, rowInSlide) => {
            const rowIdxInRange = rowInSlide ? parseInt(rowInSlide) : 1;
            const globalRowIdx = (i - 1) * chunkSize + rowIdxInRange;
            return `{${key}_${globalRowIdx}}`;
        });
        
        // 💡 중요: 도형 ID(Shape ID)는 슬라이드 파일 내부에서만 유니크하면 되므로, 
        // 억지로 id 값을 수정하여 연결선(Connector)이나 애니메이션 대상(spid) 참조를 손상시키는 로직을 제거하여 파워포인트 복구 에러 완벽 해결!
        
        // 💡 3차 정밀 패치 추가 보완: 복제 슬라이드 본문 XML 내에서 차트/스마트아트가 가리키는 관계 ID(rId)가 사라짐에 따라 
        // 발생할 수 있는 '정의되지 않은 관계 참조 오류'를 원천 차단하기 위해, 해당 개체를 감싸는 <p:graphicFrame> 요소를 본문에서 안전하게 통째로 지워줍니다.
        slideNStr = slideNStr.replace(/<p:graphicFrame>([\s\S]*?)<\/p:graphicFrame>/gi, (match, content) => {
            if (content.includes('drawingml/2006/chart') || 
                content.includes('drawingml/2006/diagram') || 
                content.includes('chartUserShapes')) {
                return '';
            }
            return match;
        });
        
        zip.file(slidePath, slideNStr);
        if (sld1RelsXml) {
            // 💡 정밀 패치: 슬라이드별 고유 관계(슬라이드 노트, 댓글 등, 그리고 특히 차트/스마트아트 공유 락 충돌 방지)의 중복 지정으로 인한 
            // 파워포인트 엔진 내 '중복 타겟 리소스 참조 충돌'을 방지하기 위해 해당 관계 태그를 안전하게 필터링하여 지워줍니다.
            const cleanSldRelsXml = sld1RelsXml.replace(/<Relationship [^>]*Type="[^"]*(notesSlide|comments|commentsExtended|chart|diagramDrawing|chartUserShapes)[^"]*"[^>]*\/>\s*/gi, '');
            zip.file(`ppt/slides/_rels/${slideFileName}.rels`, cleanSldRelsXml);
        }
    }

    // 5. 메타데이터 정교한 청소 후 신규 조립
    
    // [Presentation.xml] - 기존 슬라이드 삭제(1번 제외) 후 새 슬라이드 삽입
    if (sldIdLstMatch && slide1SldIdTag) {
        const updatedSldIdLst = `<p:sldIdLst>${slide1SldIdTag}${newSldIdEntries}</p:sldIdLst>`;
        const newPresXml = presXml.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, updatedSldIdLst);
        zip.file('ppt/presentation.xml', newPresXml);
    }

    // [[Content_Types].xml] - 기존 1번 제외한 슬라이드 Override만 청소 후 재생성하여 주입 (대소문자 무시 i 플래그 필수)
    // 💡 정밀 패치: 1번 슬라이드의 Override는 원본 형태 그대로 보존하고, slide2.xml 등 2번 이상 복제 슬라이드에 해당하는 엘리먼트만 제거합니다.
    let cleanCtXml = ctXml.replace(/<Override [^>]*PartName="\/ppt\/slides\/slide(?!1\.xml)\d+\.xml"[^>]*ContentType="application\/vnd\.openxmlformats-officedocument\.presentationml\.slide\+xml"[^>]*\/>\s*/gi, '');
    const newCtXml = cleanCtXml.replace('</Types>', `${newContentTypeEntries}</Types>`);
    zip.file('[Content_Types].xml', newCtXml);

    // [presentation.xml.rels] - 기존 1번 제외한 슬라이드 Relationship만 청소 후 재생성하여 주입 (대소문자 무시 i 플래그 필수)
    // 💡 정밀 패치: 1번 슬라이드의 Relationship 정보는 완벽하게 원본 그대로 격리 보존하고, 나머지 slide2.xml 등만 제거합니다.
    let cleanPresRelsXml = presRelsXml.replace(/<Relationship [^>]*Type="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships\/slide"[^>]*Target="[^"]*slide(?!1\.xml)\d+\.xml"[^>]*\/>\s*/gi, '');
    const newPresRelsXml = cleanPresRelsXml.replace('</Relationships>', `${newRelEntries}</Relationships>`);
    zip.file('ppt/_rels/presentation.xml.rels', newPresRelsXml);

    // [app.xml] - 슬라이드 개수 업데이트 (불안정한 TitlesOfParts 수동 구조 변경 대신, 가장 안전하고 명확하게 개수 속성만 교체)
    const appXml = zip.file('docProps/app.xml')?.asText();
    if (appXml) {
        const newAppXml = appXml.replace(/<Slides>\d+<\/Slides>/, `<Slides>${count}</Slides>`);
        zip.file('docProps/app.xml', newAppXml);
    }
}

/**
 * PPT 템플릿과 데이터를 머지하여 PPT를 생성합니다.
 */
export async function generatePptFromTemplate(pptTemplateFile, dataRows, generationMode = 'single') {
    const templateArrayBuffer = await pptTemplateFile.arrayBuffer();

    if (generationMode === 'single') {
        try {
            const zip = new PizZip(templateArrayBuffer);
            const templateChunkSize = detectTemplateChunkSize(zip);
            const slideCount = Math.ceil(dataRows.length / templateChunkSize);
            
            console.log(`PPT v15 Patching: Rows=${dataRows.length}, ChunkSize=${templateChunkSize}, Slides=${slideCount}`);
            
            duplicateSlides(zip, slideCount, templateChunkSize);

            const doc = new Docxtemplater(zip, {
                paragraphLoop: true,
                linebreaks: true,
                nullGetter() { return ''; }
            });

            const flatData = {};
            dataRows.forEach((rowObj, idx) => {
                const rowNum = idx + 1;
                for (const key in rowObj) {
                    let val = rowObj[key];
                    if (typeof val === 'string') {
                        // 엑셀에서 넘어온 \r\n을 \n으로 정규화하여 PPT 내 이중 공백 방지
                        val = val.replace(/\r\n/g, '\n');
                    }
                    flatData[`${key}_${rowNum}`] = val;
                }
            });

            doc.render(flatData);

            const blob = doc.getZip().generate({
                type: 'blob',
                mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
            });

            // 파일명: PPT 양식 파일명 그대로 사용 (확장자 제거 후 재사용)
            const templateBaseName = pptTemplateFile.name.replace(/\.pptx$/i, '');
            await saveFileWithLocationPicker(blob, `${templateBaseName}.pptx`);
        } catch (error) {
            console.error('단일 PPT 생성 오류:', error);
            throw error;
        }
    } else {
        // 분할 모드 등 (필요시 duplicateSlidesV15 적용)
    }
}

/**
 * PPT 내 지정한 텍스트의 디자인을 일괄 변경합니다 (윤곽선: 흰색 실선, 투명도 100%).
 */
export async function applyTextDesignToPpt(pptFile, targetText) {
    if (!pptFile) {
        throw new Error('PPT 파일이 필요합니다.');
    }
    const trimmedTargetText = targetText ? targetText.trim() : '';

    let arrayBuffer;
    try {
        arrayBuffer = await pptFile.arrayBuffer();
    } catch (readErr) {
        console.error('PPT 파일 읽기 오류:', readErr);
        const errName = readErr?.name || '';
        const errMsg = readErr?.message || '';
        if (errName === 'NotReadableError' || /could not be read|permission|lock/i.test(errMsg)) {
            throw new Error(`파일을 읽을 수 없습니다 (${pptFile.name}). 파워포인트에서 파일이 열려 있거나 Google Drive/OneDrive 클라우드 동기화가 진행 중인지 확인한 후 다시 시도해주세요.`);
        }
        throw new Error(`파일 읽기 실패 (${pptFile.name}): ${errMsg || errName || '알 수 없는 읽기 오류'}`);
    }

    if (!arrayBuffer || arrayBuffer.byteLength === 0) {
        throw new Error(`파일 크기가 0바이트입니다 (${pptFile.name}). Google Drive/OneDrive 파일이 PC에 완전히 동기화되었는지 확인해주세요.`);
    }

    let zip;
    try {
        zip = new PizZip(arrayBuffer);
    } catch (zipErr) {
        console.error('PPTX ZIP 압축 해제 오류:', zipErr);
        throw new Error(`PPTX 파일 구조를 열 수 없습니다 (${pptFile.name}). 암호가 설정되어 있거나 손상된 파일, 또는 구버전(.ppt) 파일인지 확인해주세요. (원인: ${zipErr.message || 'ZIP 파싱 실패'})`);
    }

    const allFiles = Object.keys(zip.files);
    const targetFilesSet = new Set();

    if (trimmedTargetText !== '') {
        const rawTarget = trimmedTargetText.replace(/\s+/g, '');
        const checkFiles = allFiles.filter(p => p.endsWith('.xml') && 
            (p.startsWith('ppt/slides/slide') || p.startsWith('ppt/slideLayouts/') || p.startsWith('ppt/slideMasters/'))
        );
        
        checkFiles.forEach(slidePath => {
            let slideText = '';
            const filesInSlide = [slidePath];

            const slideFileName = slidePath.split('/').pop();
            const relsPath = slidePath.replace(slideFileName, '_rels/' + slideFileName + '.rels');
            if (zip.files[relsPath]) {
                try {
                    const parser = new DOMParser();
                    const relsStr = zip.file(relsPath).asText();
                    const relsDoc = parser.parseFromString(relsStr, 'application/xml');
                    const rels = relsDoc.getElementsByTagName('Relationship');
                    for (let i = 0; i < rels.length; i++) {
                        const target = rels[i].getAttribute('Target');
                        if (target && target.endsWith('.xml')) {
                            const targetFileName = target.split('/').pop();
                            const actualPath = Object.keys(zip.files).find(p => p.endsWith(targetFileName) && p.startsWith('ppt/'));
                            if (actualPath && !filesInSlide.includes(actualPath)) {
                                filesInSlide.push(actualPath);
                            }
                        }
                    }
                } catch (e) {
                    console.error('Error parsing rels for slide:', slidePath, e);
                }
            }

            const parser = new DOMParser();
            filesInSlide.forEach(fp => {
                try {
                    const doc = parser.parseFromString(zip.file(fp).asText(), 'application/xml');
                    const allNodes = doc.getElementsByTagName('*');
                    for (let i = 0; i < allNodes.length; i++) {
                        const localName = allNodes[i].localName || allNodes[i].tagName.split(':').pop();
                        if (localName === 't') {
                            slideText += allNodes[i].textContent;
                        }
                    }
                } catch (e) {
                    console.warn(`슬라이드 텍스트 파싱 실패 (${fp}): ${e.message}`);
                }
            });

            const rawSlideText = slideText.replace(/\s+/g, '');
            if (rawSlideText.includes(rawTarget)) {
                filesInSlide.forEach(fp => targetFilesSet.add(fp));
            }
        });
    } else {
        allFiles.forEach(path => {
            if (path.endsWith('.xml') && path.startsWith('ppt/')) {
                if (!path.includes('presentation.xml') && 
                    !path.includes('presProps.xml') && 
                    !path.includes('viewProps.xml') && 
                    !path.includes('tableStyles.xml')) {
                    targetFilesSet.add(path);
                }
            }
        });
    }

    if (targetFilesSet.size === 0) {
        throw new Error('PPT 파일에서 대상 XML을 찾을 수 없거나 대상 텍스트가 포함된 슬라이드가 없습니다.');
    }

    const parser = new DOMParser();
    const serializer = new XMLSerializer();
    const nsA = 'http://schemas.openxmlformats.org/drawingml/2006/main';

    targetFilesSet.forEach(slidePath => {
        let slideXmlStr = zip.file(slidePath).asText();
        const xmlDoc = parser.parseFromString(slideXmlStr, 'application/xml');

        const parserError = xmlDoc.getElementsByTagName('parsererror');
        if (parserError.length > 0) {
            console.error('XML Parsing Error in file:', slidePath);
            return;
        }

        function applyLnToRPr(rPr) {
            let existingLn = null;
            for (let j = 0; j < rPr.childNodes.length; j++) {
                const child = rPr.childNodes[j];
                if (child.nodeType === 1) {
                    const localName = child.localName || child.tagName.split(':').pop();
                    if (localName === 'ln') {
                        existingLn = child;
                        break;
                    }
                }
            }
            if (existingLn) {
                rPr.removeChild(existingLn);
            }

            const ln = xmlDoc.createElementNS(nsA, 'a:ln');
            ln.setAttribute('w', '9525');
            ln.setAttribute('cmpd', 'sng');

            const solidFill = xmlDoc.createElementNS(nsA, 'a:solidFill');
            const srgbClr = xmlDoc.createElementNS(nsA, 'a:srgbClr');
            srgbClr.setAttribute('val', 'FFFFFF');

            // 투명도 100% 복구
            const alpha = xmlDoc.createElementNS(nsA, 'a:alpha');
            alpha.setAttribute('val', '0');

            srgbClr.appendChild(alpha);
            solidFill.appendChild(srgbClr);
            ln.appendChild(solidFill);
            
            const prstDash = xmlDoc.createElementNS(nsA, 'a:prstDash');
            prstDash.setAttribute('val', 'solid');
            ln.appendChild(prstDash);
            
            // 파워포인트 스키마(CT_TextCharacterProperties)에서 
            // <a:ln>은 반드시 가장 첫 번째 자식 요소로 위치해야 합니다.
            // (도형의 경우 fill 다음에 ln이 오지만, 텍스트는 ln이 fill보다 먼저 와야 합니다)
            rPr.insertBefore(ln, rPr.firstChild);
        }

        const allElements = xmlDoc.getElementsByTagName('*');
        for (let i = 0; i < allElements.length; i++) {
            const el = allElements[i];
            if (el.nodeType !== 1) continue;
            const localName = el.localName || el.tagName.split(':').pop();
            
            if (localName === 'r' || localName === 'fld' || localName === 'br') {
                let rPr = null;
                for (let j = 0; j < el.childNodes.length; j++) {
                    const child = el.childNodes[j];
                    if (child.nodeType === 1) {
                        const childLocalName = child.localName || child.tagName.split(':').pop();
                        if (childLocalName === 'rPr') {
                            rPr = child;
                            break;
                        }
                    }
                }
                if (!rPr) {
                    rPr = xmlDoc.createElementNS(nsA, 'a:rPr');
                    el.insertBefore(rPr, el.firstChild);
                }
                applyLnToRPr(rPr);
            } else if (localName === 'endParaRPr' || localName === 'defRPr') {
                applyLnToRPr(el);
            }
        }

        const updatedXmlStr = serializer.serializeToString(xmlDoc);
        zip.file(slidePath, updatedXmlStr);
    });

    const blob = zip.generate({
        type: 'blob',
        mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
    });

    await saveFileWithLocationPicker(blob, buildNextVersionFileName(pptFile.name));
}

/**
 * PPT 내 텍스트를 찾아 일괄 수정합니다. (형식: "기존단어(새단어), 기존단어2(새단어2)")
 */
export async function replaceWordsInPpt(pptFile, replaceRulesStr) {
    if (!pptFile) throw new Error('PPT 파일이 필요합니다.');
    if (!replaceRulesStr || !replaceRulesStr.trim()) throw new Error('수정할 단어 규칙을 입력해주세요.');

    const rules = [];
    const parts = replaceRulesStr.split(',');
    for (const part of parts) {
        const trimmed = part.trim();
        if (!trimmed) continue;
        const match = trimmed.match(/^(.+?)\((.+?)\)$/);
        if (match) {
            rules.push({ oldWord: match[1].trim(), newWord: match[2].trim() });
        } else {
            throw new Error(`규칙 형식이 올바르지 않습니다: "${trimmed}" (올바른 형식 예: 어플리케이션(애플리케이션))`);
        }
    }

    if (rules.length === 0) throw new Error('유효한 치환 규칙이 없습니다.');

    let arrayBuffer;
    try {
        arrayBuffer = await pptFile.arrayBuffer();
    } catch (readErr) {
        console.error('PPT 파일 읽기 오류:', readErr);
        const errName = readErr?.name || '';
        const errMsg = readErr?.message || '';
        if (errName === 'NotReadableError' || /could not be read|permission|lock/i.test(errMsg)) {
            throw new Error(`파일을 읽을 수 없습니다 (${pptFile.name}). 파워포인트에서 파일이 열려 있거나 Google Drive/OneDrive 클라우드 동기화가 진행 중인지 확인한 후 다시 시도해주세요.`);
        }
        throw new Error(`파일 읽기 실패 (${pptFile.name}): ${errMsg || errName || '알 수 없는 읽기 오류'}`);
    }

    if (!arrayBuffer || arrayBuffer.byteLength === 0) {
        throw new Error(`파일 크기가 0바이트입니다 (${pptFile.name}). Google Drive/OneDrive 파일이 PC에 완전히 동기화되었는지 확인해주세요.`);
    }

    let zip;
    try {
        zip = new PizZip(arrayBuffer);
    } catch (zipErr) {
        console.error('PPTX ZIP 압축 해제 오류:', zipErr);
        throw new Error(`PPTX 파일 구조를 열 수 없습니다 (${pptFile.name}). 암호가 설정되어 있거나 손상된 파일, 또는 구버전(.ppt) 파일인지 확인해주세요. (원인: ${zipErr.message || 'ZIP 파싱 실패'})`);
    }
    const allFiles = Object.keys(zip.files);

    const targetFiles = allFiles.filter(p => p.endsWith('.xml') && p.startsWith('ppt/'));

    const parser = new DOMParser();
    const serializer = new XMLSerializer();
    let hasChanges = false;

    targetFiles.forEach(slidePath => {
        let slideXmlStr = zip.file(slidePath).asText();
        
        // 최적화: 치환할 단어가 XML 원본 문자열에 하나라도 있는지 빠른 검사
        // (파워포인트가 단어를 쪼개서 저장한 경우는 이 단순 치환 방식으로는 잡기 어려우나, 대부분의 일반 텍스트에 적용 가능)
        let containsAny = false;
        for (const rule of rules) {
            if (slideXmlStr.includes(rule.oldWord)) {
                containsAny = true;
                break;
            }
        }
        
        if (!containsAny) return;

        const xmlDoc = parser.parseFromString(slideXmlStr, 'application/xml');
        const parserError = xmlDoc.getElementsByTagName('parsererror');
        if (parserError.length > 0) return;

        let fileChanged = false;
        const allElements = xmlDoc.getElementsByTagName('*');
        
        for (let i = 0; i < allElements.length; i++) {
            const el = allElements[i];
            if (el.nodeType !== 1) continue;
            
            const localName = el.localName || el.tagName.split(':').pop();
            if (localName === 't') {
                let text = el.textContent;
                let originalText = text;
                
                for (const rule of rules) {
                    text = text.split(rule.oldWord).join(rule.newWord);
                }
                
                if (text !== originalText) {
                    el.textContent = text;
                    fileChanged = true;
                    hasChanges = true;
                }
            }
        }

        if (fileChanged) {
            zip.file(slidePath, serializer.serializeToString(xmlDoc));
        }
    });

    if (!hasChanges) {
        throw new Error('PPT 파일 내에서 해당 단어를 찾을 수 없거나 이미 모두 수정되었습니다.');
    }

    const blob = zip.generate({
        type: 'blob',
        mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
    });

    await saveFileWithLocationPicker(blob, buildNextVersionFileName(pptFile.name));
}

/**
 * pptxgenjs로 생성한 슬라이드(aiGenBlob)를 사용자가 업로드한 원본 마스터(masterFile)에 덮어씌웁니다.
 * 원본의 배경, 로고, 테마 색상(slideMaster, slideLayout)은 유지하면서,
 * 내용물은 AI가 새로 그린 슬라이드들로 완전히 교체하는 하이브리드 병합 엔진입니다.
 */
export async function injectSlidesIntoMaster(masterFile, aiGenBlob) {
    const masterBuffer = await masterFile.arrayBuffer();
    const aiGenBuffer = await aiGenBlob.arrayBuffer();

    const zipMaster = new PizZip(masterBuffer);
    const zipAi = new PizZip(aiGenBuffer);

    // 1. 마스터에서 사용할 기준 레이아웃 타겟 탐색 (기본적으로 첫 번째 슬라이드의 레이아웃 사용)
    let masterLayoutTarget = '../slideLayouts/slideLayout1.xml';
    const firstSlideRelsStr = zipMaster.file('ppt/slides/_rels/slide1.xml.rels')?.asText();
    if (firstSlideRelsStr) {
        const layoutMatch = firstSlideRelsStr.match(/Target="([^"]*slideLayout[^"]*)"/);
        if (layoutMatch) {
            masterLayoutTarget = layoutMatch[1];
        }
    }

    // 2. 마스터의 기존 슬라이드 모두 제거
    let ctXml = zipMaster.file('[Content_Types].xml').asText();
    ctXml = ctXml.replace(/<Override PartName="\/ppt\/slides\/slide\d+\.xml"[^>]*>\s*/g, '');

    let presRelsXml = zipMaster.file('ppt/_rels/presentation.xml.rels').asText();
    presRelsXml = presRelsXml.replace(/<Relationship Id="[^"]+" Type="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships\/slide" Target="[^"]+"\s*\/>\s*/g, '');

    let presXml = zipMaster.file('ppt/presentation.xml').asText();
    presXml = presXml.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, '<p:sldIdLst></p:sldIdLst>');

    // 기존 슬라이드 파일 삭제
    for (const key of Object.keys(zipMaster.files)) {
        if (key.startsWith('ppt/slides/slide') || key.startsWith('ppt/slides/_rels/slide')) {
            zipMaster.remove(key);
        }
    }

    // 3. AI가 생성한 슬라이드들을 마스터에 주입
    const aiSlides = Object.keys(zipAi.files).filter(k => k.match(/^ppt\/slides\/slide\d+\.xml$/));
    
    let rIdCounter = 1000;
    let sldIdCounter = 2000;
    
    let newOverrides = '';
    let newPresRels = '';
    let newSldIds = '';

    for (let i = 1; i <= aiSlides.length; i++) {
        const slidePath = `ppt/slides/slide${i}.xml`;
        const relsPath = `ppt/slides/_rels/slide${i}.xml.rels`;
        
        const slideStr = zipAi.file(slidePath)?.asText();
        let relsStr = zipAi.file(relsPath)?.asText();
        
        if (!slideStr || !relsStr) continue;
        // 레이아웃 참조를 마스터의 레이아웃으로 변경
        relsStr = relsStr.replace(/Target="([^"]*slideLayout[^"]*)"/, `Target="${masterLayoutTarget}"`);
        
        zipMaster.file(slidePath, slideStr);
        zipMaster.file(relsPath, relsStr);

        const rId = `rId${rIdCounter++}`;
        const sldId = sldIdCounter++;

        newOverrides += `<Override PartName="/${slidePath}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
        newPresRels += `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i}.xml"/>`;
        newSldIds += `<p:sldId id="${sldId}" r:id="${rId}"/>`;
    }

    // 변경된 메타데이터 갱신
    ctXml = ctXml.replace('</Types>', `${newOverrides}</Types>`);
    zipMaster.file('[Content_Types].xml', ctXml);

    presRelsXml = presRelsXml.replace('</Relationships>', `${newPresRels}</Relationships>`);
    zipMaster.file('ppt/_rels/presentation.xml.rels', presRelsXml);

    presXml = presXml.replace('<p:sldIdLst></p:sldIdLst>', `<p:sldIdLst>${newSldIds}</p:sldIdLst>`);
    
    // 슬라이드 개수 업데이트
    const appXmlPath = 'docProps/app.xml';
    if (zipMaster.files[appXmlPath]) {
        let appXml = zipMaster.file(appXmlPath).asText();
        appXml = appXml.replace(/<Slides>\d+<\/Slides>/, `<Slides>${aiSlides.length}</Slides>`);
        zipMaster.file(appXmlPath, appXml);
    }
    
    zipMaster.file('ppt/presentation.xml', presXml);

    const mergedBlob = zipMaster.generate({
        type: 'blob',
        mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
    });

    return mergedBlob;
}

/**
 * [신규 헬퍼 함수] 압축 파일 내의 모든 XML 및 관계(.rels) 파일에서 수직 탭 제어문자를 완벽하게 정제합니다.
 * @param {PizZip} zip_archive PizZip 압축 아카이브 객체
 * @returns {number} 정제된 세로 탭 문자의 총 개수
 */
function clean_all_vertical_tabs(zip_archive) {
    let cleaned_count = 0;
    const all_file_paths = Object.keys(zip_archive.files);
    
    all_file_paths.forEach(file_path => {
        const current_file = zip_archive.file(file_path);
        if (!current_file || current_file.dir) return;
        
        // XML 및 관계(rels) 관련 파일 등 텍스트 포맷의 파일만 정밀하게 타격
        if (file_path.endsWith('.xml') || file_path.endsWith('.rels')) {
            let file_content = current_file.asText();
            const vertical_tab_pattern = /\v/g;
            
            if (vertical_tab_pattern.test(file_content)) {
                const match_count = (file_content.match(vertical_tab_pattern) || []).length;
                cleaned_count += match_count;
                
                // 수직 탭을 일반 개행 문자(\n)로 변환
                file_content = file_content.replace(vertical_tab_pattern, '\n');
                zip_archive.file(file_path, file_content);
            }
        }
    });
    
    return cleaned_count;
}

/**
 * [신규] RGB(r,g,b) 혹은 r,g,b 혹은 HEX 형식을 6자리 HEX(대문자)로 변환하는 헬퍼 함수
 */
function parseColorToHex(colorStr) {
    const trimmed = colorStr.trim();
    
    // 1. rgb(r, g, b) 또는 RGB(r, g, b) 형태 감지
    const rgbRegex = /^rgb\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/i;
    const rgbMatch = trimmed.match(rgbRegex);
    if (rgbMatch) {
        const r = parseInt(rgbMatch[1], 10);
        const g = parseInt(rgbMatch[2], 10);
        const b = parseInt(rgbMatch[3], 10);
        if (r >= 0 && r <= 255 && g >= 0 && g <= 255 && b >= 0 && b <= 255) {
            return [r, g, b].map(x => x.toString(16).padStart(2, '0').toUpperCase()).join('');
        }
    }
    
    // 2. r, g, b 형태 감지 (예: 255, 0, 0)
    const simpleRgbRegex = /^(\d+)\s*,\s*(\d+)\s*,\s*(\d+)$/;
    const simpleRgbMatch = trimmed.match(simpleRgbRegex);
    if (simpleRgbMatch) {
        const r = parseInt(simpleRgbMatch[1], 10);
        const g = parseInt(simpleRgbMatch[2], 10);
        const b = parseInt(simpleRgbMatch[3], 10);
        if (r >= 0 && r <= 255 && g >= 0 && g <= 255 && b >= 0 && b <= 255) {
            return [r, g, b].map(x => x.toString(16).padStart(2, '0').toUpperCase()).join('');
        }
    }
    
    // 3. HEX 형태 감지 (예: #FF0000 또는 FF0000)
    const cleanHex = trimmed.replace('#', '').toUpperCase();
    const hexRegex = /^[0-9A-F]{6}$/;
    if (hexRegex.test(cleanHex)) {
        return cleanHex;
    }
    
    return null;
}

/**
 * [신규] 엘리먼트(r, fld, br, endParaRPr, defRPr)의 실질적인 폰트 크기(sz)를 상속 관계를 고려하여 정밀 추적합니다.
 */
function isElementInsideTable(el) {
    let curr = el ? el.parentNode : null;
    while (curr) {
        if (curr.nodeType === 1) {
            const name = curr.localName || (curr.tagName ? curr.tagName.split(':').pop() : '');
            if (name === 'tbl') return true;
        }
        curr = curr.parentNode;
    }
    return false;
}

function getEffectiveFontSize(el) {
    if (!el) return null;
    let sz = el.getAttribute ? el.getAttribute('sz') : null;
    if (sz) return parseInt(sz);
    
    const localName = el.localName || (el.tagName ? el.tagName.split(':').pop() : '');
    if (localName === 'r' || localName === 'fld' || localName === 'br') {
        let rPr = null;
        for (let j = 0; j < el.childNodes.length; j++) {
            const child = el.childNodes[j];
            if (child.nodeType === 1 && (child.localName === 'rPr' || (child.tagName && child.tagName.split(':').pop() === 'rPr'))) {
                rPr = child;
                break;
            }
        }
        if (rPr) {
            sz = rPr.getAttribute ? rPr.getAttribute('sz') : null;
            if (sz) return parseInt(sz);
        }
    }
    
    // 부모 단락 (<a:p>) 수준의 기본 스타일 상속 추적
    let parent = el.parentNode;
    while (parent) {
        if (parent.nodeType === 1) {
            const parentLocalName = parent.localName || (parent.tagName ? parent.tagName.split(':').pop() : '');
            if (parentLocalName === 'p') {
                let pPr = null;
                for (let j = 0; j < parent.childNodes.length; j++) {
                    const child = parent.childNodes[j];
                    if (child.nodeType === 1 && (child.localName === 'pPr' || (child.tagName && child.tagName.split(':').pop() === 'pPr'))) {
                        pPr = child;
                        break;
                    }
                }
                if (pPr) {
                    let defRPr = null;
                    for (let j = 0; j < pPr.childNodes.length; j++) {
                        const child = pPr.childNodes[j];
                        if (child.nodeType === 1 && (child.localName === 'defRPr' || (child.tagName && child.tagName.split(':').pop() === 'defRPr'))) {
                            defRPr = child;
                            break;
                        }
                    }
                    if (defRPr) {
                        sz = defRPr.getAttribute ? defRPr.getAttribute('sz') : null;
                        if (sz) return parseInt(sz);
                    }
                }
                break;
            }
        }
        parent = parent.parentNode;
    }
    return null;
}

/**
 * [신규] PPT 파일에 단어 일괄 수정과 텍스트 디자인 일괄 변경을 동시에 적용하여 Blob을 반환합니다.
 * @param {File} pptFile 처리할 PPT 파일
 * @param {Object} options { replaceRules: Array, fontRules: Array, applyDesign: boolean, targetText: string }
 * @returns {Promise<Blob>} 변환된 PPT 파일 Blob
 */
/**
 * 💡 [옵션 O: 글머리표 첫 줄 내어쓰기 간격 일괄 조정 (Bullet Hanging Indent)]
 * 슬라이드 내 글머리표(▪, •, -, 번호 등) 단락의 첫 줄 내어쓰기(Hanging Indent: marL & indent) 간격을
 * 지정된 센티미터(CM) 값(기본 0.24CM)으로 일괄 통일합니다.
 * 1cm = 360,000 EMU, 0.24cm = 86,400 EMU
 */
export function normalizeBulletHangingIndent(xmlDoc, options = {}) {
    const {
        indentCm = 0.24,             // 기본값 0.24CM
        removeEmptyParas = true,
        unifyLineSpacing = true,
        lineSpacingVal = '1.0'        // 선택된 줄간격 배율 (1.0, 1.2, 1.5 등)
    } = options;

    let totalNormalized = 0;
    let totalEmptyRemoved = 0;

    const nsA = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    const txBodies = Array.from(xmlDoc.getElementsByTagNameNS('*', 'txBody'));

    // 1cm = 360,000 EMU
    const parsedCm = parseFloat(indentCm);
    const validCm = isNaN(parsedCm) || parsedCm < 0 ? 0.24 : parsedCm;
    const targetIndentEmu = Math.round(validCm * 360000);

    const spacingNum = parseFloat(lineSpacingVal || '1.0') || 1.0;
    const targetSpcPct = String(Math.round(spacingNum * 100000)); // 1.0 -> 100000, 1.2 -> 120000, 1.5 -> 150000

    const isBulletSymbol = (txt) => {
        return /^\s*[▪•·\-\s*‣►▶●○※–]/.test(txt);
    };

    const isNumberedList = (txt) => {
        return /^\s*(\d+[.)]|[가-힣a-zA-Z][.)])\s+/.test(txt);
    };

    const hasNativeBullet = (pEl) => {
        const pPrs = pEl.getElementsByTagNameNS('*', 'pPr');
        if (pPrs.length > 0) {
            const pPr = pPrs[0];
            const buChar = pPr.getElementsByTagNameNS('*', 'buChar');
            const buAutoNum = pPr.getElementsByTagNameNS('*', 'buAutoNum');
            const buNone = pPr.getElementsByTagNameNS('*', 'buNone');
            if ((buChar.length > 0 || buAutoNum.length > 0) && buNone.length === 0) {
                return true;
            }
        }
        return false;
    };

    const isBulletPara = (pEl, isSingleParaInBox = false) => {
        if (hasNativeBullet(pEl)) return true;

        const text = Array.from(pEl.getElementsByTagNameNS('*', 't'))
            .map(t => t.textContent || '')
            .join('');

        if (isBulletSymbol(text)) return true;

        // 단락이 1개뿐인 텍스트 상자의 경우, 단순 번호(8.1.5 등)는 제목(Title)이므로 글머리표로 취급하지 않음
        if (!isSingleParaInBox && isNumberedList(text)) return true;

        return false;
    };

    const isParaEmpty = (pEl) => {
        const text = Array.from(pEl.getElementsByTagNameNS('*', 't'))
            .map(t => t.textContent || '')
            .join('');
        return text.trim().length === 0;
    };

    for (const tb of txBodies) {
        // 표(tc) 내부 셀인지 확인
        let isInsideTable = false;
        let pNode = tb.parentNode;
        while (pNode) {
            const pTag = pNode.localName || (pNode.tagName ? pNode.tagName.split(':').pop() : '');
            if (pTag === 'tc' || pTag === 'tbl') {
                isInsideTable = true;
                break;
            }
            pNode = pNode.parentNode;
        }

        // 제목 플레이스홀더 상자인지 확인
        let isTitleBox = false;
        let spNode = tb.parentNode;
        while (spNode && spNode.localName !== 'sp' && !spNode.tagName?.endsWith(':sp')) {
            spNode = spNode.parentNode;
        }
        if (spNode) {
            const phEls = spNode.getElementsByTagNameNS('*', 'ph');
            for (let j = 0; j < phEls.length; j++) {
                const type = phEls[j].getAttribute('type');
                if (type === 'title' || type === 'ctrTitle' || type === 'subTitle') {
                    isTitleBox = true;
                    break;
                }
            }
        }

        const paragraphs = Array.from(tb.childNodes).filter(
            n => n.nodeType === 1 && (n.localName === 'p' || (n.tagName && n.tagName.endsWith(':p')))
        );
        if (paragraphs.length < 1) continue;

        // 단일 단락 여부
        const isSinglePara = paragraphs.length === 1;

        // 제목 상자이거나, 표 내부에서 네이티브 글머리표가 없는 일반 셀인 경우 건너뜀
        if (isTitleBox) continue;
        if (isInsideTable && !paragraphs.some(p => hasNativeBullet(p))) continue;

        const hasBullets = paragraphs.some(p => isBulletPara(p, isSinglePara));
        if (!hasBullets) continue;

        // 1. 글머리 항목 사이의 불필요한 빈 줄(엔터 공백) 자동 제거
        if (removeEmptyParas && paragraphs.length >= 2) {
            const toRemove = [];
            for (let i = 0; i < paragraphs.length; i++) {
                const p = paragraphs[i];
                if (isParaEmpty(p)) {
                    const prevIsBullet = i > 0 && isBulletPara(paragraphs[i - 1], false);
                    const nextIsBullet = i < paragraphs.length - 1 && isBulletPara(paragraphs[i + 1], false);
                    if (prevIsBullet || nextIsBullet) {
                        toRemove.push(p);
                    }
                }
            }

            if (toRemove.length > 0 && toRemove.length < paragraphs.length) {
                toRemove.forEach(p => {
                    tb.removeChild(p);
                    totalEmptyRemoved++;
                });
            }
        }

        // 갱신된 단락 목록
        const remainingParas = Array.from(tb.childNodes).filter(
            n => n.nodeType === 1 && (n.localName === 'p' || (n.tagName && n.tagName.endsWith(':p')))
        );

        // 모든 글머리 단락의 첫 줄 내어쓰기 간격(marL & indent) 및 줄간격(lnSpc) 일괄 조정
        for (let i = 0; i < remainingParas.length; i++) {
            const p = remainingParas[i];
            if (!isBulletPara(p, remainingParas.length === 1)) continue;

            let pPr = p.getElementsByTagNameNS('*', 'pPr')[0] || p.getElementsByTagName('a:pPr')[0];
            if (!pPr) {
                pPr = xmlDoc.createElementNS(nsA, 'a:pPr');
                if (p.firstChild) p.insertBefore(pPr, p.firstChild);
                else p.appendChild(pPr);
            }

            let changed = false;

            // 💡 [핵심] 첫 줄 내어쓰기(Hanging Indent) 계산 및 적용
            // startPos: 글머리 기호의 시작 위치 (기존 여백 보존)
            const curMarL = parseInt(pPr.getAttribute('marL') || '0', 10);
            const curIndent = parseInt(pPr.getAttribute('indent') || '0', 10);
            const startPos = Math.max(0, curMarL + curIndent);

            const newIndent = -targetIndentEmu; // 음수: 첫 줄 내어쓰기
            const newMarL = startPos + targetIndentEmu; // 둘째 줄 및 본문 시작 위치

            if (pPr.getAttribute('marL') !== String(newMarL) || pPr.getAttribute('indent') !== String(newIndent)) {
                pPr.setAttribute('marL', String(newMarL));
                pPr.setAttribute('indent', String(newIndent));
                changed = true;
            }

            // 단락 뒤 간격 (spcAft) 제거 (아래로 밀려 떨어지는 벌어짐 방지)
            const existingSpcAft = pPr.getElementsByTagNameNS('*', 'spcAft')[0] || pPr.getElementsByTagName('a:spcAft')[0];
            if (existingSpcAft) {
                pPr.removeChild(existingSpcAft);
                changed = true;
            }

            // 💡 [핵심] 줄간격 (lnSpc) 선택된 배율(1.0, 1.2, 1.5 등)로 통일
            // DrawingML ECMA-376 CT_TextParagraphProperties 스키마 규격상
            // lnSpc는 반드시 pPr의 최상단 첫 번째 자식(firstChild)이어야 파워포인트에서 무시되지 않고 100% 정상 렌더링됨!
            if (unifyLineSpacing) {
                const curLnSpc = pPr.getElementsByTagNameNS('*', 'lnSpc')[0] || pPr.getElementsByTagName('a:lnSpc')[0];
                if (!curLnSpc) {
                    const lnSpcEl = xmlDoc.createElementNS(nsA, 'a:lnSpc');
                    const pctEl = xmlDoc.createElementNS(nsA, 'a:spcPct');
                    pctEl.setAttribute('val', targetSpcPct);
                    lnSpcEl.appendChild(pctEl);
                    if (pPr.firstChild) {
                        pPr.insertBefore(lnSpcEl, pPr.firstChild);
                    } else {
                        pPr.appendChild(lnSpcEl);
                    }
                    changed = true;
                } else {
                    const pctEl = curLnSpc.getElementsByTagNameNS('*', 'spcPct')[0] || curLnSpc.getElementsByTagName('a:spcPct')[0];
                    if (pctEl) {
                        if (pctEl.getAttribute('val') !== targetSpcPct) {
                            pctEl.setAttribute('val', targetSpcPct);
                            changed = true;
                        }
                    } else {
                        while (curLnSpc.firstChild) {
                            curLnSpc.removeChild(curLnSpc.firstChild);
                        }
                        const pctElNew = xmlDoc.createElementNS(nsA, 'a:spcPct');
                        pctElNew.setAttribute('val', targetSpcPct);
                        curLnSpc.appendChild(pctElNew);
                        changed = true;
                    }
                    // DrawingML 스키마 순서 정합성 보장: lnSpc를 항상 pPr의 맨 앞으로 이동
                    if (pPr.firstChild !== curLnSpc) {
                        pPr.insertBefore(curLnSpc, pPr.firstChild);
                        changed = true;
                    }
                }
            }

            if (changed) {
                totalNormalized++;
            }
        }
    }

    return { totalNormalized, totalEmptyRemoved };
}

export async function processPptBatch(pptFile, options) {
    if (!pptFile) throw new Error('PPT 파일이 필요합니다.');
    
    const { 
        replaceRules = [], 
        fontRules = [], 
        fontSizeRules = [],
        roundFontSizes = false,
        roundFontSizeMode = 'ceil',
        optimizeTableFont = false,
        optimizeTableFontThreshold = 8.5,
        optimizeTableFontTargetSize = 10,
        optimizeSmallFontScope = 'all',
        applyTableBodyStyle = true,
        tableBodyFontSize = 10,
        tableHeaderFontSize = 11,
        tableFirstColFontSize = 10,
        applyDesign = false, 
        applyTableDesign = false, 
        applyFirstRowHeaderStyle = true,
        applyFirstColHeaderStyle = false,
        excludeSingleRowHeaderStyle = true,
        targetText = '',
        applySpecialCharClean = false,
        replaceNbs = false,
        unifyBullets = false,
        clean_vertical_tab = false,
        add_title_page_numbers = false,
        add_space_before_parenthesis = false,
        fix_title_numbering = false,
        textColorRulesStr = '',
        preventWordWrap = false,
        clearAltText = false,
        fixLangErrFlags = false,
        clearSpeakerNotes = false,
        customFirstSlideNum = null,
        applyFormatReset = false,
        topHeaderMiddleAlign = true,
        applyBulletSpacing = false,
        bulletIndentCm = '0.24',             // 옵션 O: 글머리표 첫 줄 내어쓰기 간격 (기본 0.24CM)
        bulletSpacingCustomVal = undefined,  // 하위 호환
        removeEmptyParasInBullets = true,
        unifyBulletLineSpacing = true,
        bulletLineSpacingVal = '1.0',
        applyDocMetadata = false,
        docMetaTitle = '',
        docMetaCreator = ''
    } = options;

    const hasDocMetaChange = applyDocMetadata && ((docMetaTitle && docMetaTitle.trim()) || (docMetaCreator && docMetaCreator.trim()));

    if (replaceRules.length === 0 && fontRules.length === 0 && !applyDesign && fontSizeRules.length === 0 && !roundFontSizes && !optimizeTableFont && !applyTableDesign && !applySpecialCharClean && !add_title_page_numbers && !add_space_before_parenthesis && !fix_title_numbering && (!textColorRulesStr || !textColorRulesStr.trim()) && !preventWordWrap && !clearAltText && !fixLangErrFlags && !clearSpeakerNotes && !applyFormatReset && !applyBulletSpacing && !hasDocMetaChange && (customFirstSlideNum === null || customFirstSlideNum === undefined)) {
        throw new Error('적용할 변경 사항이 없습니다.');
    }

    const textColorRules = [];
    if (textColorRulesStr && textColorRulesStr.trim()) {
        // 줄바꿈 또는 세미콜론으로 규칙 구분
        const parts = textColorRulesStr.split(/[\n;]+/);
        for (const part of parts) {
            const trimmed = part.trim();
            if (!trimmed) continue;
            
            const lastOpenParen = trimmed.lastIndexOf('(');
            const lastCloseParen = trimmed.lastIndexOf(')');
            
            if (lastOpenParen !== -1 && lastCloseParen !== -1 && lastCloseParen > lastOpenParen) {
                const oldColorPart = trimmed.substring(0, lastOpenParen).trim();
                const newColorPart = trimmed.substring(lastOpenParen + 1, lastCloseParen).trim();
                
                const oldColorHex = parseColorToHex(oldColorPart);
                const newColorHex = parseColorToHex(newColorPart);
                
                if (!oldColorHex || !newColorHex) {
                    throw new Error(`색상 규칙의 형식이 올바르지 않습니다: "${trimmed}" (색상값은 RGB 혹은 HEX 형식이어야 합니다. 예: rgb(255,0,0) 또는 255,0,0)`);
                }
                
                textColorRules.push({ oldColor: oldColorHex, newColor: newColorHex });
            } else {
                throw new Error(`색상 규칙 형식이 올바르지 않습니다: "${trimmed}" (올바른 형식 예: rgb(255,0,0)(rgb(0,0,255)) 또는 255,0,0(0,0,255))`);
            }
        }
    }

    let arrayBuffer;
    try {
        arrayBuffer = await pptFile.arrayBuffer();
    } catch (readErr) {
        console.error('PPT 파일 읽기 오류:', readErr);
        const errName = readErr?.name || '';
        const errMsg = readErr?.message || '';
        if (errName === 'NotReadableError' || /could not be read|permission|lock/i.test(errMsg)) {
            throw new Error(`파일을 읽을 수 없습니다 (${pptFile.name}). 파워포인트에서 파일이 열려 있거나 Google Drive/OneDrive 클라우드 동기화가 진행 중인지 확인한 후 다시 시도해주세요.`);
        }
        throw new Error(`파일 읽기 실패 (${pptFile.name}): ${errMsg || errName || '알 수 없는 읽기 오류'}`);
    }

    if (!arrayBuffer || arrayBuffer.byteLength === 0) {
        throw new Error(`파일 크기가 0바이트입니다 (${pptFile.name}). Google Drive/OneDrive 파일이 PC에 완전히 동기화되었는지 확인해주세요.`);
    }

    let zip;
    try {
        zip = new PizZip(arrayBuffer);
    } catch (zipErr) {
        console.error('PPTX ZIP 압축 해제 오류:', zipErr);
        throw new Error(`PPTX 파일 구조를 열 수 없습니다 (${pptFile.name}). 암호가 설정되어 있거나 손상된 파일, 또는 구버전(.ppt) 파일인지 확인해주세요. (원인: ${zipErr.message || 'ZIP 파싱 실패'})`);
    }
    
    let allFiles = Object.keys(zip.files);
    let hasChanges = false;
    let total_cleaned_vt = 0;
    let totalNotesDeleted = 0;
    let appliedFirstSlideNum = null;
    let totalSlideCount = 0;

    // 💡 [옵션 L: 슬라이드 노트(발표자 노트) 일괄 삭제]
    if (clearSpeakerNotes) {
        // 1. 슬라이드 rels에서 notesSlide 관계 제거
        const slideRels = allFiles.filter(p => p.startsWith('ppt/slides/_rels/slide') && p.endsWith('.xml.rels'));
        slideRels.forEach(relPath => {
            const relFile = zip.file(relPath);
            if (!relFile) return;
            const relXml = relFile.asText();
            const newRelXml = relXml.replace(/<Relationship[^>]*Type="[^"]*\/notesSlide"[^>]*(\/>|>[\s\S]*?<\/Relationship>)\s*/gi, '');
            if (newRelXml !== relXml) {
                zip.file(relPath, newRelXml);
                hasChanges = true;
            }
        });

        // 2. ppt/notesSlides/ 파일들 zip에서 완전 제거
        const notesFiles = allFiles.filter(p => p.startsWith('ppt/notesSlides/'));
        notesFiles.forEach(f => {
            if (f.endsWith('.xml') && !f.includes('_rels')) {
                totalNotesDeleted++;
            }
            zip.remove(f);
            hasChanges = true;
        });

        // 3. [Content_Types].xml 에서 notesSlide Override 태그 제거
        if (zip.files['[Content_Types].xml']) {
            const ctFile = zip.file('[Content_Types].xml');
            let ctXml = ctFile.asText();
            const newCtXml = ctXml.replace(/<Override[^>]*PartName="\/ppt\/notesSlides\/[^"]*"[^>]*(\/>|>[\s\S]*?<\/Override>)\s*/gi, '');
            if (newCtXml !== ctXml) {
                zip.file('[Content_Types].xml', newCtXml);
                hasChanges = true;
            }
        }

        // 파일 목록 동기화
        allFiles = Object.keys(zip.files);
    }

    if (clean_vertical_tab) {
        total_cleaned_vt += clean_all_vertical_tabs(zip);
    }
    
    const parser = new DOMParser();
    const serializer = new XMLSerializer();
    const nsA = 'http://schemas.openxmlformats.org/drawingml/2006/main';

    // 슬라이드 파일 장수 추출 (폴백용)
    const extractSlideNum = (pathStr) => {
        const m = pathStr.match(/\d+/);
        return m ? parseInt(m[0], 10) : 0;
    };

    // 상대 경로 해석 헬퍼 (slide -> slideLayout -> slideMaster 등)
    const resolveZipPath = (basePartPath, target) => {
        if (!target) return null;
        if (target.startsWith('/')) return target.slice(1);
        const parts = basePartPath.split('/');
        parts.pop();
        for (const seg of target.split('/')) {
            if (!seg || seg === '.') continue;
            if (seg === '..') parts.pop();
            else parts.push(seg);
        }
        return parts.join('/');
    };

    // OOXML 파트별 .rels 관계 목록 읽기 (PizZip 동기식)
    const readPartRelsList = (partPath) => {
        const slashIdx = partPath.lastIndexOf('/');
        const dir = slashIdx >= 0 ? partPath.slice(0, slashIdx) : '';
        const file = slashIdx >= 0 ? partPath.slice(slashIdx + 1) : partPath;
        const relsPath = dir ? `${dir}/_rels/${file}.rels` : `_rels/${file}.rels`;
        if (!zip.files[relsPath]) return [];
        try {
            const relsStr = zip.file(relsPath).asText();
            const relsDoc = parser.parseFromString(relsStr, 'application/xml');
            const relNodes = Array.from(relsDoc.getElementsByTagName('Relationship'));
            return relNodes.map(n => ({
                id: n.getAttribute('Id') || '',
                type: n.getAttribute('Type') || '',
                target: n.getAttribute('Target') || ''
            }));
        } catch {
            return [];
        }
    };

    // ppt/presentation.xml의 <p:sldIdLst> 실제 표시 순서대로 슬라이드 경로 반환
    const getOrderedSlideFiles = () => {
        const fallback = allFiles
            .filter(k => k.startsWith('ppt/slides/slide') && k.endsWith('.xml') && !k.includes('_rels'))
            .sort((a, b) => extractSlideNum(a) - extractSlideNum(b));

        if (!zip.files['ppt/presentation.xml']) return fallback;
        try {
            const presXmlStr = zip.file('ppt/presentation.xml').asText();
            const presDoc = parser.parseFromString(presXmlStr, 'application/xml');
            const sldIdLst = presDoc.getElementsByTagNameNS('*', 'sldIdLst')[0];
            if (!sldIdLst) return fallback;
            const presRels = readPartRelsList('ppt/presentation.xml');
            const relMap = new Map(presRels.map(r => [r.id, r.target]));
            const ordered = [];
            const seen = new Set();
            const sldIdNodes = Array.from(sldIdLst.getElementsByTagNameNS('*', 'sldId'));
            sldIdNodes.forEach(node => {
                const rid = node.getAttribute('r:id') || node.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || '';
                const target = rid ? relMap.get(rid) : null;
                if (target) {
                    const resolved = resolveZipPath('ppt/presentation.xml', target);
                    if (resolved && zip.files[resolved] && !seen.has(resolved)) {
                        ordered.push(resolved);
                        seen.add(resolved);
                    }
                }
            });
            return ordered.length > 0 ? ordered : fallback;
        } catch {
            return fallback;
        }
    };

    // 레이아웃/마스터 개체 틀(placeholder) 좌표 추출 및 캐시
    const phXfrmCache = new Map();
    const extractPhXfrmsFromXml = (xmlStr) => {
        const map = {};
        try {
            const doc = parser.parseFromString(xmlStr, 'application/xml');
            if (doc.getElementsByTagName('parsererror').length > 0) return map;
            const spNodes = Array.from(doc.getElementsByTagNameNS('*', 'sp'));
            spNodes.forEach(sp => {
                const ph = sp.getElementsByTagNameNS('*', 'ph')[0];
                if (!ph) return;
                const off = sp.getElementsByTagNameNS('*', 'off')[0];
                if (!off) return;
                const xAttr = off.getAttribute('x');
                const yAttr = off.getAttribute('y');
                if (xAttr === null || yAttr === null) return;
                const phType = ph.getAttribute('type') || '';
                const phIdx = ph.getAttribute('idx') || '';
                const effType = phType || 'body';
                const xfrm = { x: parseInt(xAttr, 10), y: parseInt(yAttr, 10) };
                if (phIdx) {
                    map[`${effType}|${phIdx}`] = xfrm;
                    if (!map[`idx:${phIdx}`]) map[`idx:${phIdx}`] = xfrm;
                }
                if (phType && !map[`type:${phType}`]) {
                    map[`type:${phType}`] = xfrm;
                }
            });
        } catch {
            // ignore
        }
        return map;
    };

    const getLayoutPhXfrms = (slidePath) => {
        const rels = readPartRelsList(slidePath);
        const layoutRel = rels.find(r => r.type.endsWith('/slideLayout'));
        if (!layoutRel) return {};
        const layoutPath = resolveZipPath(slidePath, layoutRel.target);
        if (!layoutPath) return {};
        if (phXfrmCache.has(layoutPath)) return phXfrmCache.get(layoutPath);

        let combined = {};
        const layoutRels = readPartRelsList(layoutPath);
        const masterRel = layoutRels.find(r => r.type.endsWith('/slideMaster'));
        if (masterRel) {
            const masterPath = resolveZipPath(layoutPath, masterRel.target);
            if (masterPath && zip.files[masterPath]) {
                combined = { ...combined, ...extractPhXfrmsFromXml(zip.file(masterPath).asText()) };
            }
        }
        if (zip.files[layoutPath]) {
            combined = { ...combined, ...extractPhXfrmsFromXml(zip.file(layoutPath).asText()) };
        }
        phXfrmCache.set(layoutPath, combined);
        return combined;
    };

    const slideFileList = getOrderedSlideFiles();
    totalSlideCount = slideFileList.length;

    if (totalSlideCount === 0) {
        throw new Error(`PPTX 파일 내에 슬라이드(ppt/slides/slide*.xml)가 존재하지 않습니다 (${pptFile.name}).`);
    }

    // 💡 [옵션 M: 슬라이드 시작 번호(firstSlideNum) 순차/개별 지정]
    if (customFirstSlideNum !== null && customFirstSlideNum !== undefined && !isNaN(customFirstSlideNum)) {
        if (zip.files['ppt/presentation.xml']) {
            const presXmlStr = zip.file('ppt/presentation.xml').asText();
            const presDoc = parser.parseFromString(presXmlStr, 'application/xml');
            let presEl = presDoc.getElementsByTagName('p:presentation')[0];
            if (!presEl) {
                const allEls = presDoc.getElementsByTagName('*');
                for (let i = 0; i < allEls.length; i++) {
                    if ((allEls[i].localName || allEls[i].tagName.split(':').pop()) === 'presentation') {
                        presEl = allEls[i];
                        break;
                    }
                }
            }
            if (presEl) {
                presEl.setAttribute('firstSlideNum', String(customFirstSlideNum));
                zip.file('ppt/presentation.xml', serializer.serializeToString(presDoc));
                hasChanges = true;
                appliedFirstSlideNum = customFirstSlideNum;
            }
        }
    }
    
    let totalTablesCount = 0; // PPT 내에 감지된 총 테이블(표) 요소 개수 누적기
    let totalHeaderRowsApplied = 0; // 첫 행 헤더 스타일이 적용된 표 개수 카운터
    let totalReplacedWords = 0;
    let totalReplacedFonts = 0;
    let totalReplacedFontSizes = 0;
    let totalReplacedTextDesigns = 0;
    let totalSpecialCharsCleaned = 0;
    let totalTitleSpacesAdded = 0;
    let totalTextColorReplaced = 0;
    let totalWordWrapPrevented = 0;
    let totalLangFixed = 0;
    let totalErrFlagsCleared = 0;
    let totalFormatResetCount = 0;
    let totalBulletSpacingNormalized = 0;
    let totalEmptyParasRemoved = 0;
    let totalNumberingFixed = 0;
    let totalTitlePageNumsUpdated = 0;
    let docMetadataUpdated = false;
    let appliedDocMetaTitle = '';
    let appliedDocMetaCreator = '';

    // 💡 [옵션 Q: PPT 파일 정보(문서 속성: 제목 · 만든이) 일괄 변경 (docProps/core.xml)]
    if (hasDocMetaChange) {
        const DC_NS = 'http://purl.org/dc/elements/1.1/';
        const CP_NS = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
        const trimmedTitle = (docMetaTitle || '').trim();
        const trimmedCreator = (docMetaCreator || '').trim();

        const defaultCoreXml =
            `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
            `<cp:coreProperties xmlns:cp="${CP_NS}" xmlns:dc="${DC_NS}" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"/>`;

        const corePath = 'docProps/core.xml';
        const existingCore = zip.file(corePath);
        const coreXmlStr = existingCore ? existingCore.asText() : defaultCoreXml;
        const coreDoc = parser.parseFromString(coreXmlStr, 'application/xml');
        const rootEl = coreDoc.documentElement;

        if (rootEl && coreDoc.getElementsByTagName('parsererror').length === 0) {
            const setCoreProp = (nsUri, prefix, localName, value) => {
                let node = coreDoc.getElementsByTagNameNS('*', localName)[0]
                    || coreDoc.getElementsByTagName(`${prefix}:${localName}`)[0];
                if (!node) {
                    node = coreDoc.createElementNS(nsUri, `${prefix}:${localName}`);
                    rootEl.appendChild(node);
                }
                node.textContent = value;
            };

            if (trimmedTitle) {
                setCoreProp(DC_NS, 'dc', 'title', trimmedTitle);
                appliedDocMetaTitle = trimmedTitle;
                docMetadataUpdated = true;
            }
            if (trimmedCreator) {
                setCoreProp(DC_NS, 'dc', 'creator', trimmedCreator);
                setCoreProp(CP_NS, 'cp', 'lastModifiedBy', trimmedCreator);
                appliedDocMetaCreator = trimmedCreator;
                docMetadataUpdated = true;
            }

            if (docMetadataUpdated) {
                zip.file(corePath, serializer.serializeToString(coreDoc));
                hasChanges = true;
            }
        }
    }

    // 💡 [1단계: 모든 슬라이드 제목 괄호 앞 공백 전수 보정]
    // add_title_page_numbers 실행 여부나 동일 제목 반복 여부와 무관하게,
    // add_space_before_parenthesis가 켜져 있으면 모든 슬라이드의 제목 Shape을 순회하며 '글자(내용)' -> '글자 (내용)'으로 100% 보정
    if (add_space_before_parenthesis) {
        const slide_files = slideFileList;

        slide_files.forEach(slide_path => {
            const slide_xml_str = zip.file(slide_path).asText();
            const xml_doc = parser.parseFromString(slide_xml_str, 'application/xml');
            
            // 제목 Shape 추출
            let title_text = "";
            let title_nodes = [];
            
            const shapes = xml_doc.getElementsByTagNameNS('*', 'sp');
            for (let i = 0; i < shapes.length; i++) {
                const sp = shapes[i];
                const c_nv_pr = sp.getElementsByTagNameNS('*', 'cNvPr')[0];
                const ph = sp.getElementsByTagNameNS('*', 'ph')[0];
                
                let is_title_shape = false;
                if (c_nv_pr) {
                    const sp_name = (c_nv_pr.getAttribute('name') || '').toLowerCase();
                    if (sp_name.includes('title') || sp_name.includes('header') || sp_name.includes('제목') || sp_name.includes('헤더')) {
                        is_title_shape = true;
                    }
                }
                if (ph) {
                    const ph_type = ph.getAttribute('type');
                    if (ph_type === 'title' || ph_type === 'ctrTitle' || ph_type === 'subTitle') {
                        is_title_shape = true;
                    }
                }
                
                if (is_title_shape) {
                    const tx_body = sp.getElementsByTagNameNS('*', 'txBody')[0];
                    if (tx_body) {
                        const t_elements = tx_body.getElementsByTagNameNS('*', 't');
                        if (t_elements.length > 0) {
                            const nodes_arr = Array.from(t_elements);
                            const text_content = nodes_arr.map(n => n.textContent || '').join('').trim();
                            if (text_content) {
                                title_text = text_content;
                                title_nodes = nodes_arr;
                                break;
                            }
                        }
                    }
                }
            }

            if (title_nodes.length > 0) {
                const regex = /([^\s])\(([^)]+?)\)/g;
                if (regex.test(title_text)) {
                    const matchCount = (title_text.match(regex) || []).length;
                    title_nodes[0].textContent = title_text.replace(regex, "$1 ($2)");
                    for (let n_idx = 1; n_idx < title_nodes.length; n_idx++) {
                        title_nodes[n_idx].textContent = "";
                    }
                    totalTitleSpacesAdded += matchCount;
                    
                    const updated_xml = serializer.serializeToString(xml_doc);
                    zip.file(slide_path, updated_xml);
                    hasChanges = true;
                }
            }
        });
    }

    // 💡 [1.5단계: 상단 넘버링(1·2·3레벨) 분석 및 넘버링 오류 자동 수정]
    if (fix_title_numbering) {
        const slide_files = slideFileList;

        const romanMap = { I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6, VII: 7, VIII: 8, IX: 9, X: 10 };
        const unicodeRomanMap = { 'Ⅰ': 1, 'Ⅱ': 2, 'Ⅲ': 3, 'Ⅳ': 4, 'Ⅴ': 5, 'Ⅵ': 6, 'Ⅶ': 7, 'Ⅷ': 8, 'Ⅸ': 9, 'Ⅹ': 10 };
        const romanRegex = /^\s*(I|II|III|IV|V|VI|VII|VIII|IX|X|Ⅰ|Ⅱ|Ⅲ|Ⅳ|Ⅴ|Ⅵ|Ⅶ|Ⅷ|Ⅸ|Ⅹ)(\.\s*|\s+)(.*)$/i;
        // 번호 뒤에 반드시 점(.) 또는 공백이 와야 함 ('1/31', '10%' 등 분수/수치 오매칭 방지)
        const numRegex = /^\s*(\d+(?:\.\d+)*)(\.\s*|\s+)(.*)$/;
        const yearRegex = /^\s*(19|20)\d{2}\b/;
        const fractionRegex = /^\s*\d+\s*\/\s*\d+\b/;
        const stripPageSuffix = (t) => String(t || '').replace(/\s*\(\s*\d+\s*\/\s*\d+\s*\)\s*$/, '').trim();
        const extractFullTopicKey = (t) => stripPageSuffix(t).replace(/\s+/g, '');
        // '>' 하위 주제 구분자 앞의 핵심 제목(공백 정규화)으로 동일 소절 여부 판별
        const extractMainTopicKey = (t) => {
            const noPage = stripPageSuffix(t);
            const mainPart = noPage.split(/\s*[>›»]\s*/)[0].trim();
            return mainPart.replace(/\s+/g, '');
        };

        const replaceFirstRunText = (nodes, newText) => {
            if (!nodes || nodes.length === 0) return;
            nodes[0].textContent = newText;
            for (let ni = 1; ni < nodes.length; ni++) {
                nodes[ni].textContent = '';
            }
        };

        let lastL1Num = null;
        let lastL2Major = null;
        let lastL2Sub = null;
        let lastL2OrigSub = null;
        let lastL2MainKey = '';
        let lastL2FullKey = '';
        let lastL3Major = null;
        let lastL3Minor = null;
        let lastL3Sub = null;
        let lastL3OrigSub = null;
        let lastL3MainKey = '';
        let lastL3FullKey = '';

        slide_files.forEach(slide_path => {
            const slide_xml_str = zip.file(slide_path).asText();
            const xml_doc = parser.parseFromString(slide_xml_str, 'application/xml');
            const layoutPhMap = getLayoutPhXfrms(slide_path);
            let slideModified = false;

            const shapes = Array.from(xml_doc.getElementsByTagNameNS('*', 'sp'));
            const headerCandidates = [];

            shapes.forEach(sp => {
                const txBody = sp.getElementsByTagNameNS('*', 'txBody')[0];
                if (!txBody) return;
                const tNodes = Array.from(txBody.getElementsByTagNameNS('*', 't'));
                if (tNodes.length === 0) return;
                const rawTxt = tNodes.map(n => n.textContent || '').join('');
                const txt = rawTxt.trim();
                if (!txt || txt.startsWith('<') || yearRegex.test(txt) || fractionRegex.test(txt) || txt.length > 60 || txt.includes('|')) return;

                const cNvPr = sp.getElementsByTagNameNS('*', 'cNvPr')[0];
                const ph = sp.getElementsByTagNameNS('*', 'ph')[0];
                const spName = cNvPr ? (cNvPr.getAttribute('name') || '').toLowerCase() : '';
                const hasPh = Boolean(ph);
                const phType = ph ? (ph.getAttribute('type') || '') : '';
                const phIdx = ph ? (ph.getAttribute('idx') || '') : '';
                const isTitleShape = ['title', 'ctrTitle', 'subTitle'].includes(phType) ||
                    spName.includes('title') || spName.includes('header') || spName.includes('제목') || spName.includes('헤더');

                const off = sp.getElementsByTagNameNS('*', 'off')[0];
                let x = off && off.getAttribute('x') !== null ? parseInt(off.getAttribute('x'), 10) : null;
                let y = off && off.getAttribute('y') !== null ? parseInt(off.getAttribute('y'), 10) : null;

                // 슬라이드 XML에 좌표가 생략된 개체 틀(placeholder)은 레이아웃/마스터 좌표를 상속
                if (hasPh && (x === null || y === null)) {
                    const effType = phType || 'body';
                    const inherited = (phIdx && layoutPhMap[`${effType}|${phIdx}`])
                        || (phIdx && layoutPhMap[`idx:${phIdx}`])
                        || (phType && layoutPhMap[`type:${phType}`])
                        || null;
                    if (inherited) {
                        if (x === null) x = inherited.x;
                        if (y === null) y = inherited.y;
                    }
                }

                // 상단 헤더 후보: 제목 개체 틀, 상단 마스터 개체 틀(y < 1,300,000), 또는 최상단 일반 텍스트 상자(y < 750,000)
                // (y ≈ 957,000 위치의 프로세스 메타 바 등 본문 상단 도형 오인 방지)
                if (isTitleShape || (hasPh && y !== null && y < 1300000) || (!hasPh && y !== null && y < 750000)) {
                    headerCandidates.push({ txt, rawTxt, tNodes, x, y, hasPh, isTitleShape });
                }
            });

            let level1Num = null;
            let level1FromRight = false;
            let level1FromPh = false;
            const level2Shapes = [];
            let level3Info = null;

            headerCandidates.forEach(cand => {
                const { txt, rawTxt, tNodes, x, hasPh, isTitleShape } = cand;
                const isRight = x !== null && x >= 5500000;
                const rM = txt.match(romanRegex);
                const nM = txt.match(numRegex);

                if (rM && (isRight || !level1FromRight)) {
                    if (!level1FromPh || hasPh) {
                        const key = rM[1].toUpperCase();
                        level1Num = romanMap[key] || unicodeRomanMap[rM[1]] || null;
                        if (isRight) level1FromRight = true;
                        if (hasPh && isRight) level1FromPh = true;
                    }
                } else if (nM) {
                    const parts = nM[1].split('.').map(n => parseInt(n, 10));
                    const rest = (nM[3] || '').trim();
                    if (!rest || rest.startsWith('/')) return;

                    if (parts.length === 1 && isRight) {
                        // 레이아웃/마스터 개체 틀(예: idx=11)이 이미 잡혔으면 일반 도형이 덮어쓰지 못하도록 보호
                        if (!level1FromPh || hasPh) {
                            level1Num = parts[0];
                            level1FromRight = true;
                            if (hasPh) level1FromPh = true;
                        }
                    } else if (parts.length === 2) {
                        level2Shapes.push({ txt, rawTxt, tNodes, parts, sep: nM[2] || ' ', rest: nM[3] || '', isTitleShape, hasPh });
                    } else if (parts.length >= 3) {
                        if (!level3Info || isTitleShape) {
                            level3Info = { txt, rawTxt, tNodes, parts, sep: nM[2] || ' ', rest: nM[3] || '', isTitleShape, hasPh };
                        }
                    }
                }
            });

            if (level1Num !== null) {
                lastL1Num = level1Num;
            }
            const activeL1 = level1Num ?? lastL1Num;

            // 2레벨 (A.B) 분석 및 보정 (좌상단 중분류 개체 틀과 2단 메인 제목이 공존하는 슬라이드 포함)
            let activeL2Major = null;
            let activeL2Sub = null;
            let l2ChangedFromPrev = false;

            if (level2Shapes.length > 0) {
                // 좌상단 중분류(!isTitleShape)를 대표 2레벨로 우선 선택, 없으면 첫 2단 제목 사용
                const primaryL2 = level2Shapes.find(s => !s.isTitleShape) || level2Shapes[0];
                const primaryMainKey = extractMainTopicKey(primaryL2.rest);
                const primaryFullKey = extractFullTopicKey(primaryL2.rest);
                const origMajor = primaryL2.parts[0];
                const origSub = primaryL2.parts[1];

                let expMajor = activeL1 !== null ? activeL1 : origMajor;
                let expSub = origSub;

                if (lastL2Major !== null && lastL2Sub !== null) {
                    if (expMajor === lastL2Major) {
                        const isSameFullTopic = Boolean(primaryFullKey && primaryFullKey === lastL2FullKey);
                        const isSameMainTopic = Boolean(primaryMainKey && primaryMainKey === lastL2MainKey);
                        const isSameOrigGroup = (origSub === lastL2Sub || origSub === lastL2OrigSub);

                        if (isSameFullTopic) {
                            // 완전 동일 중분류 연속 시 직전 교정된 번호 유지
                            expSub = lastL2Sub;
                        } else if (isSameMainTopic && isSameOrigGroup) {
                            // 동일 중분류 내 '>' 하위주제 연속(예: 2.1 개요 -> 2.1 개요 > 경과) 시 번호 유지
                            expSub = lastL2Sub;
                        } else if (origSub === lastL2Sub + 1) {
                            // 정상 순차 증가 유지 (하위주제 변경과 함께 번호가 1 증가한 경우도 존중)
                            expSub = lastL2Sub + 1;
                        } else if (origSub === lastL2Sub && primaryMainKey && !isSameMainTopic) {
                            // 다른 중분류 제목인데 번호가 그대로 머문 경우 +1 보정
                            expSub = lastL2Sub + 1;
                        } else if (origSub !== lastL2Sub && origSub !== lastL2Sub + 1) {
                            // 순차성 단절 시 +1 보정
                            expSub = lastL2Sub + 1;
                        }
                    } else {
                        // 새로운 장으로 넘어감
                        if (origSub !== 1) expSub = 1;
                    }
                }

                l2ChangedFromPrev = (lastL2Major !== null && (expMajor !== lastL2Major || expSub !== lastL2Sub));

                // 슬라이드 내 모든 2단 번호 개체(중분류 + 2단 제목)에 일관되게 보정 반영
                level2Shapes.forEach(item => {
                    if (item.parts[0] !== expMajor || item.parts[1] !== expSub) {
                        const leadingWs = (item.rawTxt.match(/^\s*/) || [''])[0];
                        const normalizedSep = item.sep || ' ';
                        const fixedTxt = `${leadingWs}${expMajor}.${expSub}${normalizedSep}${item.rest}`.replace(/\s+$/, '');
                        if (fixedTxt.trim() !== item.txt) {
                            replaceFirstRunText(item.tNodes, fixedTxt);
                            totalNumberingFixed++;
                            slideModified = true;
                        }
                    }
                });

                activeL2Major = expMajor;
                activeL2Sub = expSub;
                lastL2Major = expMajor;
                lastL2Sub = expSub;
                lastL2OrigSub = origSub;
                lastL2MainKey = primaryMainKey;
                lastL2FullKey = primaryFullKey;
            }

            // 3레벨 (A.B.C) 분석 및 보정
            if (level3Info) {
                const { txt, rawTxt, tNodes, parts, sep, rest } = level3Info;
                const mainL3Key = extractMainTopicKey(rest);
                const fullL3Key = extractFullTopicKey(rest);
                const origMajor = parts[0];
                const origMinor = parts[1];
                const origSub = parts[2];

                let expMajor = activeL2Major !== null ? activeL2Major : (activeL1 !== null ? activeL1 : origMajor);
                let expMinor = activeL2Sub !== null ? activeL2Sub : origMinor;
                let expSub = origSub;

                if (lastL3Major !== null && lastL3Minor !== null && lastL3Sub !== null) {
                    if (expMajor === lastL3Major && expMinor === lastL3Minor) {
                        const isSameFullTopic = Boolean(fullL3Key && fullL3Key === lastL3FullKey);
                        const isSameMainTopic = Boolean(mainL3Key && mainL3Key === lastL3MainKey);
                        const isSameOrigGroup = (origSub === lastL3Sub || origSub === lastL3OrigSub);

                        if (isSameFullTopic) {
                            // 완전 동일 소분류 연속 (예: (1/4) -> (2/4)) 시 직전 교정된 번호 유지
                            expSub = lastL3Sub;
                        } else if (isSameMainTopic && isSameOrigGroup) {
                            // 동일 소분류 내 '>' 하위주제 연속 (예: 2.3.1 업무 기능 정의서 > A -> 2.3.1 업무 기능 정의서 > B) 시 번호 유지
                            expSub = lastL3Sub;
                        } else if (origSub === lastL3Sub + 1) {
                            // 정상 순차 증가 유지 (예: 2.10.1 종합 > 이슈 -> 2.10.2 종합 > 개선방향)
                            expSub = lastL3Sub + 1;
                        } else if (origSub === lastL3Sub && mainL3Key && !isSameMainTopic) {
                            // 주 제목이 바뀌었는데 번호가 그대로 머문 경우 +1 보정
                            expSub = lastL3Sub + 1;
                        } else if (origSub !== lastL3Sub && origSub !== lastL3Sub + 1) {
                            // 순차성 단절 시 +1 보정
                            expSub = lastL3Sub + 1;
                        }
                    } else {
                        // 새로운 2레벨로 넘어감
                        if (origSub !== 1) expSub = 1;
                    }
                } else if (origSub !== 1 && (l2ChangedFromPrev || expMinor === 1)) {
                    // 이전 2레벨에서 넘어온 첫 3레벨 또는 1절의 첫 3레벨이 1이 아닌 번호로 시작한 경우 보정
                    // (부분 분할 파일의 첫 슬라이드가 2.4.3 등으로 시작하는 경우는 유지)
                    expSub = 1;
                }

                if (origMajor !== expMajor || origMinor !== expMinor || origSub !== expSub) {
                    const leadingWs = (rawTxt.match(/^\s*/) || [''])[0];
                    const normalizedSep = sep || ' ';
                    const fixedTxt = `${leadingWs}${expMajor}.${expMinor}.${expSub}${normalizedSep}${rest}`.replace(/\s+$/, '');
                    if (fixedTxt.trim() !== txt) {
                        replaceFirstRunText(tNodes, fixedTxt);
                        totalNumberingFixed++;
                        slideModified = true;
                    }
                }

                lastL3Major = expMajor;
                lastL3Minor = expMinor;
                lastL3Sub = expSub;
                lastL3OrigSub = origSub;
                lastL3MainKey = mainL3Key;
                lastL3FullKey = fullL3Key;
            }

            if (slideModified) {
                zip.file(slide_path, serializer.serializeToString(xml_doc));
                hasChanges = true;
            }
        });
    }

    // 💡 [2단계: 동일 제목 슬라이드 일련번호 자동 추가 및 기존 (k/N) 오표기 재정렬] (선택 시에만 실행)
    if (add_title_page_numbers) {
        const slide_files = slideFileList;
            
        const slide_titles = []; // [{ slidePath, xmlDoc, titleText, baseTitle, titleNodes }]
        
        slide_files.forEach(slide_path => {
            const slide_xml_str = zip.file(slide_path).asText();
            const xml_doc = parser.parseFromString(slide_xml_str, 'application/xml');
            
            // 제목 Shape 추출 (1·1.5단계 보정이 완료된 최신 텍스트 반영)
            let title_text = "";
            let title_nodes = [];
            
            const shapes = xml_doc.getElementsByTagNameNS('*', 'sp');
            for (let i = 0; i < shapes.length; i++) {
                const sp = shapes[i];
                const c_nv_pr = sp.getElementsByTagNameNS('*', 'cNvPr')[0];
                const ph = sp.getElementsByTagNameNS('*', 'ph')[0];
                
                let is_title_shape = false;
                if (c_nv_pr) {
                    const sp_name = (c_nv_pr.getAttribute('name') || '').toLowerCase();
                    if (sp_name.includes('title') || sp_name.includes('header') || sp_name.includes('제목') || sp_name.includes('헤더')) {
                        is_title_shape = true;
                    }
                }
                if (ph) {
                    const ph_type = ph.getAttribute('type');
                    if (ph_type === 'title' || ph_type === 'ctrTitle' || ph_type === 'subTitle') {
                        is_title_shape = true;
                    }
                }
                
                if (is_title_shape) {
                    const tx_body = sp.getElementsByTagNameNS('*', 'txBody')[0];
                    if (tx_body) {
                        const t_elements = tx_body.getElementsByTagNameNS('*', 't');
                        if (t_elements.length > 0) {
                            const nodes_arr = Array.from(t_elements);
                            const text_content = nodes_arr.map(n => n.textContent || '').join('').trim();
                            if (text_content) {
                                title_text = text_content;
                                title_nodes = nodes_arr;
                                break;
                            }
                        }
                    }
                }
            }
            
            // 기존에 붙어있던 (k/N) 일련번호 제거한 순수 기본 제목 추출
            const baseTitle = title_text.replace(/\s*\(\s*\d+\s*\/\s*\d+\s*\)\s*$/, '').trim();
            slide_titles.push({
                slidePath: slide_path,
                xmlDoc: xml_doc,
                titleText: title_text,
                baseTitle: baseTitle,
                titleNodes: title_nodes
            });
        });
        
        // 연속 반복 기본 제목 구간(Run) 분석
        let current_title = "";
        let run_start_idx = -1;
        let run_count = 0;
        const title_runs = [];
        
        for (let i = 0; i < slide_titles.length; i++) {
            const t = slide_titles[i].baseTitle;
            if (t !== "" && t === current_title) {
                run_count++;
            } else {
                if (run_count >= 1) {
                    title_runs.push({
                        start_idx: run_start_idx,
                        end_idx: i - 1,
                        title_text: current_title,
                        count: run_count
                    });
                }
                current_title = t;
                run_start_idx = i;
                run_count = t !== "" ? 1 : 0;
            }
        }
        if (run_count >= 1) {
            title_runs.push({
                start_idx: run_start_idx,
                end_idx: slide_titles.length - 1,
                title_text: current_title,
                count: run_count
            });
        }
        
        // 분석 결과에 맞춰 일련번호 주입(2장 이상) 또는 불필요한 (1/N) 정리(1장) 및 저장
        title_runs.forEach(run => {
            for (let idx = 0; idx < run.count; idx++) {
                const slide_idx = run.start_idx + idx;
                const slide_info = slide_titles[slide_idx];
                const t_nodes = slide_info.titleNodes;
                
                if (t_nodes.length > 0) {
                    const expectedText = run.count >= 2
                        ? `${run.title_text} (${idx + 1}/${run.count})`
                        : run.title_text;

                    if (expectedText !== slide_info.titleText) {
                        t_nodes[0].textContent = expectedText;
                        for (let n_idx = 1; n_idx < t_nodes.length; n_idx++) {
                            t_nodes[n_idx].textContent = "";
                        }
                        totalTitlePageNumsUpdated++;
                        const updated_xml = serializer.serializeToString(slide_info.xmlDoc);
                        zip.file(slide_info.slidePath, updated_xml);
                        hasChanges = true;
                    }
                }
            }
        });
    }
    
    // 타겟 슬라이드 XML 파일 목록 (마스터, 레이아웃, 테마 파일의 OpenXML 오염 방지를 위해 실제 슬라이드로 엄격 한정)
    const targetFiles = allFiles.filter(p => p.endsWith('.xml') && p.startsWith('ppt/slides/slide'));
    
    // 💡 폰트 교체 및 단어 치환 대상 파일 목록 (슬라이드 + 마스터 + 레이아웃 텍스트 박스 폰트 일괄 적용)
    const textAndFontTargetFiles = allFiles.filter(p => p.endsWith('.xml') && (
        p.startsWith('ppt/slides/slide') ||
        p.startsWith('ppt/slideMasters/slideMaster') ||
        p.startsWith('ppt/slideLayouts/slideLayout')
    ));



    // 텍스트 디자인 대상 탐색 로직 (적용 시에만)
    const designTargetFilesSet = new Set();
    const trimmedTargetText = targetText ? targetText.trim() : '';
    const rawTarget = trimmedTargetText.replace(/\s+/g, '');

    if (applyDesign) {
        if (trimmedTargetText !== '') {
            targetFiles.forEach(slidePath => {
                if (slidePath.startsWith('ppt/theme/')) return; // 테마는 디자인 변경 대상에서 제외
                
                let slideText = '';
                const filesInSlide = [slidePath];

                const slideFileName = slidePath.split('/').pop();
                const relsPath = slidePath.replace(slideFileName, '_rels/' + slideFileName + '.rels');
                if (zip.files[relsPath]) {
                    try {
                        const relsStr = zip.file(relsPath).asText();
                        const relsDoc = parser.parseFromString(relsStr, 'application/xml');
                        const rels = relsDoc.getElementsByTagName('Relationship');
                        for (let i = 0; i < rels.length; i++) {
                            const target = rels[i].getAttribute('Target');
                            if (target && target.endsWith('.xml')) {
                                const targetFileName = target.split('/').pop();
                                const actualPath = allFiles.find(p => p.endsWith(targetFileName) && p.startsWith('ppt/'));
                                if (actualPath && !filesInSlide.includes(actualPath)) {
                                    filesInSlide.push(actualPath);
                                }
                            }
                        }
                    } catch (e) {
                        console.error('Error parsing rels:', e);
                    }
                }

                filesInSlide.forEach(fp => {
                    try {
                        const doc = parser.parseFromString(zip.file(fp).asText(), 'application/xml');
                        const allNodes = doc.getElementsByTagName('*');
                        for (let i = 0; i < allNodes.length; i++) {
                            const localName = allNodes[i].localName || allNodes[i].tagName.split(':').pop();
                            if (localName === 't') slideText += allNodes[i].textContent;
                        }
                    } catch (e) {
                        console.warn(`슬라이드 텍스트 파싱 실패 (${fp}): ${e.message}`);
                    }
                });

                if (slideText.replace(/\s+/g, '').includes(rawTarget)) {
                    filesInSlide.forEach(fp => designTargetFilesSet.add(fp));
                }
            });
        } else {
            targetFiles.forEach(path => {
                if (!path.startsWith('ppt/theme/')) designTargetFilesSet.add(path);
            });
        }
    }

    // 💡 [옵션 N: 슬라이드 마스터/레이아웃 플레이스홀더 사양 사전 캐싱 (홈 > 다시 설정 자동화)]
    const layoutSpecMap = {}; // layoutPath -> { [phKey]: { xfrm, bodyPr, spPr, pPr, defRPr, fontName } }
    if (applyFormatReset) {
        // 1. 테마 글꼴 맵 구축 (themePath -> { majorEa, minorEa, majorLatin, minorLatin })
        const themeFontMap = {};
        const themeFiles = allFiles.filter(k => k.startsWith('ppt/theme/') && k.endsWith('.xml'));
        themeFiles.forEach(tPath => {
            try {
                const tXml = zip.file(tPath).asText();
                const tDoc = parser.parseFromString(tXml, 'application/xml');
                const fontScheme = tDoc.getElementsByTagNameNS('*', 'fontScheme')[0];
                if (fontScheme) {
                    const majorFont = fontScheme.getElementsByTagNameNS('*', 'majorFont')[0];
                    const minorFont = fontScheme.getElementsByTagNameNS('*', 'minorFont')[0];
                    const mjEa = majorFont ? majorFont.getElementsByTagNameNS('*', 'ea')[0] : null;
                    const mnEa = minorFont ? minorFont.getElementsByTagNameNS('*', 'ea')[0] : null;
                    const mjLatin = majorFont ? majorFont.getElementsByTagNameNS('*', 'latin')[0] : null;
                    const mnLatin = minorFont ? minorFont.getElementsByTagNameNS('*', 'latin')[0] : null;
                    themeFontMap[tPath] = {
                        majorEa: (mjEa && mjEa.getAttribute('typeface')) ? mjEa.getAttribute('typeface') : 'KoPub돋움체 Bold',
                        minorEa: (mnEa && mnEa.getAttribute('typeface')) ? mnEa.getAttribute('typeface') : 'KoPub돋움체 Medium',
                        majorLatin: (mjLatin && mjLatin.getAttribute('typeface')) ? mjLatin.getAttribute('typeface') : 'KoPub돋움체 Bold',
                        minorLatin: (mnLatin && mnLatin.getAttribute('typeface')) ? mnLatin.getAttribute('typeface') : 'KoPub돋움체 Medium'
                    };
                }
            } catch (tErr) {
                console.warn(`테마 파싱 건너뜀 (${tPath}):`, tErr);
            }
        });

        // 2. 슬라이드 레이아웃 파싱 및 마스터/테마 글꼴 연계
        const layoutFiles = allFiles.filter(k => k.startsWith('ppt/slideLayouts/slideLayout') && k.endsWith('.xml'));
        layoutFiles.forEach(lPath => {
            try {
                const lFileName = lPath.split('/').pop();
                const lRelsPath = `ppt/slideLayouts/_rels/${lFileName}.rels`;
                let themeFonts = { majorEa: 'KoPub돋움체 Bold', minorEa: 'KoPub돋움체 Medium' };

                if (zip.files[lRelsPath]) {
                    const relsStr = zip.file(lRelsPath).asText();
                    const masterMatch = relsStr.match(/Target="(?:\.\.\/)?slideMasters\/(slideMaster\d+\.xml)"/i);
                    if (masterMatch) {
                        const mRelsPath = `ppt/slideMasters/_rels/${masterMatch[1]}.rels`;
                        if (zip.files[mRelsPath]) {
                            const mRelsStr = zip.file(mRelsPath).asText();
                            const themeMatch = mRelsStr.match(/Target="(?:\.\.\/)?theme\/(theme\d+\.xml)"/i);
                            if (themeMatch && themeFontMap[`ppt/theme/${themeMatch[1]}`]) {
                                themeFonts = themeFontMap[`ppt/theme/${themeMatch[1]}`];
                            }
                        }
                    }
                }

                const lXml = zip.file(lPath).asText();
                const lDoc = parser.parseFromString(lXml, 'application/xml');
                const sps = Array.from(lDoc.getElementsByTagNameNS('*', 'sp'));
                const phDict = {};

                sps.forEach(sp => {
                    const ph = sp.getElementsByTagNameNS('*', 'ph')[0];
                    if (!ph) return;
                    const type = ph.getAttribute('type') || 'body';
                    const idx = ph.getAttribute('idx') || '0';
                    const key = `${type}_${idx}`;

                    const xfrm = sp.getElementsByTagNameNS('*', 'xfrm')[0];
                    const bodyPr = sp.getElementsByTagNameNS('*', 'bodyPr')[0];
                    const spPr = sp.getElementsByTagNameNS('*', 'spPr')[0];
                    const txBody = sp.getElementsByTagNameNS('*', 'txBody')[0];
                    const pPr = txBody ? (txBody.getElementsByTagNameNS('*', 'lvl1pPr')[0] || txBody.getElementsByTagNameNS('*', 'pPr')[0]) : null;

                    // defRPr 탐색: lvl1pPr, pPr, lstStyle 내부의 defRPr 중 서식이 실질적으로 정의된 노드 추출
                    let defRPr = null;
                    if (txBody) {
                        const defRPrs = txBody.getElementsByTagNameNS('*', 'defRPr');
                        for (let d = 0; d < defRPrs.length; d++) {
                            const cur = defRPrs[d];
                            if (cur.hasAttribute('sz') || cur.getElementsByTagNameNS('*', 'ea').length > 0 || cur.getElementsByTagNameNS('*', 'solidFill').length > 0) {
                                defRPr = cur;
                                break;
                            }
                        }
                        if (!defRPr && defRPrs.length > 0) defRPr = defRPrs[0];
                    }

                    // 테마 참조(+mj-ea, +mn-ea)를 실제 마스터 글꼴명으로 해석
                    let fontName = themeFonts.majorEa;
                    if (defRPr) {
                        const eaNode = defRPr.getElementsByTagNameNS('*', 'ea')[0];
                        const eaTf = eaNode ? eaNode.getAttribute('typeface') : null;
                        if (eaTf === '+mn-ea') fontName = themeFonts.minorEa;
                        else if (eaTf && eaTf !== '+mj-ea') fontName = eaTf;
                    }

                    // 레이아웃 자체의 상단 목차/타이틀 플레이스홀더 bodyPr도 텍스트 맞춤 중간(anchor="ctr") 보장
                    if (bodyPr && topHeaderMiddleAlign) {
                        const off = xfrm ? xfrm.getElementsByTagNameNS('*', 'off')[0] : null;
                        const yVal = off ? parseInt(off.getAttribute('y') || '9999999', 10) : 9999999;
                        if (yVal < 1600000 || ['title', 'ctrTitle', 'subTitle', 'hdr'].includes(type) || ['10', '11', '12', '13'].includes(idx)) {
                            bodyPr.setAttribute('anchor', 'ctr');
                        }
                    }

                    phDict[key] = {
                        type,
                        idx,
                        xfrm: xfrm ? xfrm.cloneNode(true) : null,
                        bodyPr: bodyPr ? bodyPr.cloneNode(true) : null,
                        spPr: spPr ? spPr.cloneNode(true) : null,
                        pPr: pPr ? pPr.cloneNode(true) : null,
                        defRPr: defRPr ? defRPr.cloneNode(true) : null,
                        fontName: fontName
                    };
                });

                layoutSpecMap[lPath] = phDict;
                zip.file(lPath, serializer.serializeToString(lDoc));
            } catch (lErr) {
                console.warn(`레이아웃 파싱 건너뜀 (${lPath}):`, lErr);
            }
        });
    }

    const parseErrorFiles = [];

    textAndFontTargetFiles.forEach(slidePath => {
        const zipEntry = zip.file(slidePath);
        if (!zipEntry) return;
        let slideXmlStr = zipEntry.asText();
        let fileChanged = false;
        let designChanged = false;
        const isActualSlide = slidePath.startsWith('ppt/slides/slide');
        

        
        // [선제 조치] XML 파싱 에러를 유발하는 수직 탭(\x0b, \u000b) 제어문자를 일반 개행(\n)으로 먼저 문자열 치환
        if (clean_vertical_tab) {
            const vt_count = (slideXmlStr.match(/\v/g) || []).length;
            if (vt_count > 0) {
                totalSpecialCharsCleaned += vt_count;
                slideXmlStr = slideXmlStr.replace(/\v/g, '\n');
                fileChanged = true;
                hasChanges = true;
            }
        }
        
        const xmlDoc = parser.parseFromString(slideXmlStr, 'application/xml');
        if (xmlDoc.getElementsByTagName('parsererror').length > 0) {
            console.error(`XML 파싱 오류 (${slidePath}):`, xmlDoc.getElementsByTagName('parsererror')[0]?.textContent);
            parseErrorFiles.push(slidePath);
            return;
        }
        
        const allElements = Array.from(xmlDoc.getElementsByTagName('*'));
        
        // 1. 단어 일괄 수정 \u0026 3. 폰트 일괄 교체 \u0026 4. 폰트 크기 변경 통합 루프
        for (let i = 0; i < allElements.length; i++) {
            const el = allElements[i];
            if (el.nodeType !== 1) continue;
            
            const localName = el.localName || el.tagName.split(':').pop();
            
            // 단어 수정 및 특수문자 정제 (t 태그)
            if (localName === 't' && (replaceRules.length > 0 || applySpecialCharClean)) {
                let text = el.textContent;
                let originalText = text;

                // 슬라이드 번호·날짜·바닥글 플레이스홀더 및 '장 - 번호' 형식 상자 여부 확인 (형식 보존용)
                let isPageNumPlaceholder = false;
                let ancestorSp = el.parentNode;
                while (ancestorSp) {
                    const aTag = ancestorSp.localName || (ancestorSp.tagName ? ancestorSp.tagName.split(':').pop() : '');
                    if (aTag === 'sp') {
                        const phEls2 = ancestorSp.getElementsByTagNameNS('*', 'ph');
                        for (let pi = 0; pi < phEls2.length; pi++) {
                            const phType2 = phEls2[pi].getAttribute('type');
                            if (phType2 === 'sldNum' || phType2 === 'dt' || phType2 === 'ftr') {
                                isPageNumPlaceholder = true;
                                break;
                            }
                        }
                        if (!isPageNumPlaceholder) {
                            const fldEls = ancestorSp.getElementsByTagNameNS('*', 'fld');
                            for (let fi = 0; fi < fldEls.length; fi++) {
                                const fType = (fldEls[fi].getAttribute('type') || '').toLowerCase();
                                if (fType.includes('slidenum')) {
                                    isPageNumPlaceholder = true;
                                    break;
                                }
                            }
                        }
                        if (!isPageNumPlaceholder) {
                            const spTEls = ancestorSp.getElementsByTagNameNS('*', 't');
                            let fullSpText = '';
                            for (let ti = 0; ti < spTEls.length; ti++) {
                                fullSpText += (spTEls[ti].textContent || '');
                            }
                            const trimmedSpText = fullSpText.trim();
                            if (
                                /^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩIVX]+\s*[-–·•]\s*\d*$/.test(trimmedSpText) ||
                                /^\d+\s*[-–]\s*\d+$/.test(trimmedSpText) ||
                                /^목\s*차\s*[-–]\s*[\dⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩA-Za-z-]+$/.test(trimmedSpText)
                            ) {
                                isPageNumPlaceholder = true;
                            }
                        }
                        break;
                    }
                    ancestorSp = ancestorSp.parentNode;
                }

                // 현재 <a:t>가 속한 문단(<a:p>)의 첫 번째 텍스트 런 여부 및 문단 전체 텍스트 확인
                let isFirstTextInPara = true;
                let fullParaText = text;
                let ancestorP = el.parentNode;
                while (ancestorP) {
                    const pTag = ancestorP.localName || (ancestorP.tagName ? ancestorP.tagName.split(':').pop() : '');
                    if (pTag === 'p') {
                        const pTEls = ancestorP.getElementsByTagNameNS('*', 't');
                        let seenSelf = false;
                        fullParaText = '';
                        for (let pti = 0; pti < pTEls.length; pti++) {
                            const curT = pTEls[pti].textContent || '';
                            fullParaText += curT;
                            if (pTEls[pti] === el) seenSelf = true;
                            else if (!seenSelf && curT.trim().length > 0) {
                                isFirstTextInPara = false;
                            }
                        }
                        break;
                    }
                    ancestorP = ancestorP.parentNode;
                }
                const isStandaloneDashPara = /^\s*[-–—]+\s*$/.test(fullParaText);
                
                // [신규] 특수문자 일괄 정제
                if (applySpecialCharClean) {
                    if (replaceNbs) {
                        const nbsCount1 = text.split('\xa0').length - 1;
                        const nbsCount2 = text.split('\u00a0').length - 1;
                        if (nbsCount1 > 0 || nbsCount2 > 0) {
                            totalSpecialCharsCleaned += (nbsCount1 + nbsCount2);
                        }
                        text = text.split('\xa0').join(' ');
                        text = text.split('\u00a0').join(' ');
                    }
                    // 슬라이드 번호/날짜/바닥글 플레이스홀더, '장 - 번호' 상자, 단독 '-' 문단에는 글머리표 치환 미적용
                    if (unifyBullets && !isPageNumPlaceholder && !isStandaloneDashPara) {
                        const bulletCount = text.split('·').length - 1;
                        if (bulletCount > 0) {
                            totalSpecialCharsCleaned += bulletCount;
                        }
                        text = text.split('·').join('•');
                        
                        if (isFirstTextInPara && !/^\s*[-–—]+\s*$/.test(text)) {
                            const hyphenMatches1 = text.match(/^-(?=\s*\S)(\s+)?/) ? 1 : 0;
                            if (hyphenMatches1 > 0) {
                                totalSpecialCharsCleaned += hyphenMatches1;
                            }
                            text = text.replace(/^-(?=\s*\S)(\s+)?/, '• ');
                        }
                        // 뒤에 숫자가 바로 오거나('-') 단독 기호로 끝나는 경우는 글머리표로 오인 치환하지 않음
                        const hyphenMatches2 = (text.match(/\s+-(?!\s*\d)(?=\s*\S)(\s+)?/g) || []).length;
                        if (hyphenMatches2 > 0) {
                            totalSpecialCharsCleaned += hyphenMatches2;
                        }
                        text = text.replace(/\s+-(?!\s*\d)(?=\s*\S)(\s+)?/g, ' • ');
                    }
                }
                
                if (replaceRules.length > 0) {
                    for (const rule of replaceRules) {
                        const wordCount = text.split(rule.oldWord).length - 1;
                        if (wordCount > 0) {
                            totalReplacedWords += wordCount;
                        }
                        text = text.split(rule.oldWord).join(rule.newWord);
                    }
                }
                
                if (text !== originalText) {
                    el.textContent = text;
                    fileChanged = true;
                    hasChanges = true;
                }
            }
            
            // 폰트 교체 (latin, ea, cs 태그)
            if (fontRules.length > 0 && (localName === 'latin' || localName === 'ea' || localName === 'cs')) {
                const typeface = el.getAttribute('typeface');
                if (typeface) {
                    for (const rule of fontRules) {
                        if (typeface === rule.oldWord) {
                            el.setAttribute('typeface', rule.newWord);
                            totalReplacedFonts++;
                            fileChanged = true;
                            hasChanges = true;
                            break;
                        }
                    }
                }
            }

            // 폰트 크기 변경 (전체 일괄 적용, 매핑 적용 및 소수점 반올림/올림 적용)
            if ((fontSizeRules.length > 0 || roundFontSizes || optimizeTableFont) && !slidePath.startsWith('ppt/theme/')) {
                // 1. 텍스트 런 및 필드 수준 처리 (r, fld, br)
                if (localName === 'r' || localName === 'fld' || localName === 'br') {
                    let rPr = null;
                    for (let j = 0; j < el.childNodes.length; j++) {
                        const child = el.childNodes[j];
                        if (child.nodeType === 1 && (child.localName === 'rPr' || child.tagName.split(':').pop() === 'rPr')) {
                            rPr = child;
                            break;
                        }
                    }
                    
                    const effectiveSz = getEffectiveFontSize(el);
                    let matchedRule = false;
                    
                    if (fontSizeRules.length > 0) {
                        for (const rule of fontSizeRules) {
                            const newSzVal = Math.round(rule.newSize * 100).toString();
                            
                            if (rule.oldSize === null) {
                                // 전체 적용 모드
                                if (!rPr) {
                                    rPr = xmlDoc.createElementNS(nsA, 'a:rPr');
                                    if (el.firstChild) {
                                        el.insertBefore(rPr, el.firstChild);
                                    } else {
                                        el.appendChild(rPr);
                                    }
                                }
                                if (rPr.getAttribute('sz') !== newSzVal) {
                                    rPr.setAttribute('sz', newSzVal);
                                    totalReplacedFontSizes++;
                                    fileChanged = true;
                                    hasChanges = true;
                                }
                                matchedRule = true;
                                break;
                            } else {
                                // 매핑 모드
                                const oldSzVal = Math.round(rule.oldSize * 100);
                                // 소수점 폰트 크기 미세 오차(인코딩에 따라 sz=998 등이 9.9pt 혹은 10pt로 보임)를 완벽 대응하기 위해 ±50(±0.5pt) 범위의 오차 허용 매칭 반영
                                if (effectiveSz !== null && Math.abs(effectiveSz - oldSzVal) <= 50) {
                                    if (!rPr) {
                                        rPr = xmlDoc.createElementNS(nsA, 'a:rPr');
                                        if (el.firstChild) {
                                            el.insertBefore(rPr, el.firstChild);
                                        } else {
                                            el.appendChild(rPr);
                                        }
                                    }
                                    if (rPr.getAttribute('sz') !== newSzVal) {
                                        rPr.setAttribute('sz', newSzVal);
                                        totalReplacedFontSizes++;
                                        fileChanged = true;
                                        hasChanges = true;
                                    }
                                    matchedRule = true;
                                    break;
                                }
                            }
                        }
                    }

                    // 💡 [신규 추가 옵션] 작은 폰트 가독성 자동 보정 (표뿐만 아니라 슬라이드 전체 적용 가능)
                    const isTargetRun = (optimizeSmallFontScope === 'all') || (optimizeSmallFontScope === 'table' && isElementInsideTable(el));
                    if (!matchedRule && optimizeTableFont && effectiveSz !== null && isTargetRun) {
                        const threshold_pt = parseFloat(optimizeTableFontThreshold) || 8.5;
                        const threshold_val = Math.round(threshold_pt * 100);
                        if (effectiveSz <= threshold_val + 10) {
                            const target_pt = parseFloat(optimizeTableFontTargetSize) || 10;
                            const new_sz_val = Math.round(target_pt * 100).toString();
                            if (effectiveSz.toString() !== new_sz_val) {
                                if (!rPr) {
                                    rPr = xmlDoc.createElementNS(nsA, 'a:rPr');
                                    if (el.firstChild) el.insertBefore(rPr, el.firstChild);
                                    else el.appendChild(rPr);
                                }
                                if (rPr.getAttribute('sz') !== new_sz_val) {
                                    rPr.setAttribute('sz', new_sz_val);
                                    totalReplacedFontSizes++;
                                    fileChanged = true;
                                    hasChanges = true;
                                }
                                matchedRule = true;
                            }
                        }
                    }

                    // 💡 [신규 추가 옵션] 소수점 폰트 크기 반올림/올림 반영 (예: 7.2pt -> 8pt)
                    if (!matchedRule && roundFontSizes && effectiveSz !== null) {
                        const roundedIntPt = Math.round(effectiveSz / 100);
                        const diff = Math.abs(effectiveSz - roundedIntPt * 100);
                        if (diff > 2) {
                            const pt = effectiveSz / 100;
                            const targetPt = roundFontSizeMode === 'round' ? Math.round(pt) : Math.ceil(pt);
                            const newSzVal = Math.round(targetPt * 100).toString();
                            
                            if (effectiveSz.toString() !== newSzVal) {
                                if (!rPr) {
                                    rPr = xmlDoc.createElementNS(nsA, 'a:rPr');
                                    if (el.firstChild) {
                                        el.insertBefore(rPr, el.firstChild);
                                    } else {
                                        el.appendChild(rPr);
                                    }
                                }
                                if (rPr.getAttribute('sz') !== newSzVal) {
                                    rPr.setAttribute('sz', newSzVal);
                                    totalReplacedFontSizes++;
                                    fileChanged = true;
                                    hasChanges = true;
                                }
                            }
                        }
                    }
                }

                // 2. 단락 기본 및 종료 스타일 처리 (defRPr, endParaRPr)
                if (localName === 'defRPr' || localName === 'endParaRPr') {
                    const effectiveSz = getEffectiveFontSize(el);
                    let matchedRule = false;
                    
                    if (fontSizeRules.length > 0) {
                        for (const rule of fontSizeRules) {
                            const newSzVal = Math.round(rule.newSize * 100).toString();
                            
                            if (rule.oldSize === null) {
                                if (el.getAttribute('sz') !== newSzVal) {
                                    el.setAttribute('sz', newSzVal);
                                    totalReplacedFontSizes++;
                                    fileChanged = true;
                                    hasChanges = true;
                                }
                                matchedRule = true;
                                break;
                            } else {
                                const oldSzVal = Math.round(rule.oldSize * 100);
                                if (effectiveSz !== null && Math.abs(effectiveSz - oldSzVal) <= 50) {
                                    if (el.getAttribute('sz') !== newSzVal) {
                                        el.setAttribute('sz', newSzVal);
                                        totalReplacedFontSizes++;
                                        fileChanged = true;
                                        hasChanges = true;
                                    }
                                    matchedRule = true;
                                    break;
                                }
                            }
                        }
                    }

                    // 💡 [신규 추가 옵션] defRPr 작은 폰트 가독성 자동 보정 (표뿐만 아니라 슬라이드 전체 적용 가능)
                    const isTargetPara = (optimizeSmallFontScope === 'all') || (optimizeSmallFontScope === 'table' && isElementInsideTable(el));
                    if (!matchedRule && optimizeTableFont && effectiveSz !== null && isTargetPara) {
                        const threshold_pt = parseFloat(optimizeTableFontThreshold) || 8.5;
                        const threshold_val = Math.round(threshold_pt * 100);
                        if (effectiveSz <= threshold_val + 10) {
                            const target_pt = parseFloat(optimizeTableFontTargetSize) || 10;
                            const new_sz_val = Math.round(target_pt * 100).toString();
                            if (el.getAttribute('sz') !== new_sz_val) {
                                el.setAttribute('sz', new_sz_val);
                                totalReplacedFontSizes++;
                                fileChanged = true;
                                hasChanges = true;
                            }
                            matchedRule = true;
                        }
                    }

                    // 💡 [신규 추가 옵션] 소수점 폰트 크기 반올림/올림 반영 (defRPr, endParaRPr)
                    if (!matchedRule && roundFontSizes && effectiveSz !== null) {
                        const roundedIntPt = Math.round(effectiveSz / 100);
                        const diff = Math.abs(effectiveSz - roundedIntPt * 100);
                        if (diff > 2) {
                            const pt = effectiveSz / 100;
                            const targetPt = roundFontSizeMode === 'round' ? Math.round(pt) : Math.ceil(pt);
                            const newSzVal = Math.round(targetPt * 100).toString();
                            
                            if (el.getAttribute('sz') !== newSzVal) {
                                el.setAttribute('sz', newSzVal);
                                totalReplacedFontSizes++;
                                fileChanged = true;
                                hasChanges = true;
                            }
                        }
                    }
                }
            }

            // 3. 글자 색상 일괄 매핑 치환 (solidFill -> srgbClr val 변경)
            if (textColorRules.length > 0 && !slidePath.startsWith('ppt/theme/')) {
                if (localName === 'rPr' || localName === 'defRPr' || localName === 'endParaRPr') {
                    let solidFill = null;
                    for (let j = 0; j < el.childNodes.length; j++) {
                        const child = el.childNodes[j];
                        const childLocalName = child.localName || child.tagName.split(':').pop();
                        if (child.nodeType === 1 && childLocalName === 'solidFill') {
                            solidFill = child;
                            break;
                        }
                    }
                    
                    if (solidFill) {
                        let srgbClr = null;
                        for (let j = 0; j < solidFill.childNodes.length; j++) {
                            const child = solidFill.childNodes[j];
                            const childLocalName = child.localName || child.tagName.split(':').pop();
                            if (child.nodeType === 1 && childLocalName === 'srgbClr') {
                                srgbClr = child;
                                break;
                            }
                        }
                        
                        if (srgbClr) {
                            const currentVal = (srgbClr.getAttribute('val') || '').toUpperCase();
                            for (const rule of textColorRules) {
                                if (currentVal === rule.oldColor) {
                                    srgbClr.setAttribute('val', rule.newColor);
                                    totalTextColorReplaced++;
                                    fileChanged = true;
                                    hasChanges = true;
                                    break;
                                }
                            }
                        }
                    }
                }
            }

            // 4. 단락 한글 단어 잘림 방지 (eaLnBrk="0", latinLnBrk="0")
            if (preventWordWrap && localName === 'p' && isActualSlide) {
                let pPr = null;
                for (let j = 0; j < el.childNodes.length; j++) {
                    const child = el.childNodes[j];
                    if (child.nodeType === 1) {
                        const childLocalName = child.localName || child.tagName.split(':').pop();
                        if (childLocalName === 'pPr') {
                            pPr = child;
                            break;
                        }
                    }
                }
                
                // 💡 pPr이 없는 단락(기본 속성만 사용하는 일반 텍스트 단락)에는 새로 생성해 적용합니다.
                if (!pPr) {
                    pPr = xmlDoc.createElementNS(nsA, 'a:pPr');
                    if (el.firstChild) el.insertBefore(pPr, el.firstChild);
                    else el.appendChild(pPr);
                }

                if (!pPr.hasAttribute('eaLnBrk')) {
                    pPr.setAttribute('eaLnBrk', '0');
                    pPr.setAttribute('latinLnBrk', '0');
                    totalWordWrapPrevented++;
                    fileChanged = true;
                    hasChanges = true;
                }
            }

            // 4-1. 언어 태그(lang) 및 맞춤법 오류 표시(err) 보정
            // AI 생성 등으로 한글 텍스트런이 lang="en-US"로 잘못 태깅되면, PowerPoint 영어
            // 맞춤법 검사기가 정상 한글을 오탈자로 오인해 빨간 밑줄(err="1")로 표시합니다.
            if (fixLangErrFlags && localName === 'r' && isActualSlide) {
                let tEl = null;
                for (let j = 0; j < el.childNodes.length; j++) {
                    const child = el.childNodes[j];
                    if (child.nodeType === 1) {
                        const childLocalName = child.localName || child.tagName.split(':').pop();
                        if (childLocalName === 't') {
                            tEl = child;
                            break;
                        }
                    }
                }

                if (tEl) {
                    const runText = tEl.textContent || '';
                    const hasHangul = /[가-힣ᄀ-ᇿ㄰-㆏]/.test(runText);

                    let rPr = null;
                    for (let j = 0; j < el.childNodes.length; j++) {
                        const child = el.childNodes[j];
                        if (child.nodeType === 1) {
                            const childLocalName = child.localName || child.tagName.split(':').pop();
                            if (childLocalName === 'rPr') {
                                rPr = child;
                                break;
                            }
                        }
                    }

                    if (hasHangul && rPr && rPr.getAttribute('lang') !== 'ko-KR') {
                        rPr.setAttribute('lang', 'ko-KR');
                        totalLangFixed++;
                        fileChanged = true;
                        hasChanges = true;
                    }

                    if (rPr && rPr.hasAttribute('err')) {
                        rPr.removeAttribute('err');
                        totalErrFlagsCleared++;
                        fileChanged = true;
                        hasChanges = true;
                    }
                }
            }

            // 5. 텍스트 디자인 일괄 변경 (초심 복원: 100% 안전한 오리지널 DOM 가공 엔진)
            if (applyDesign && isActualSlide && designTargetFilesSet.has(slidePath)) {
                if (localName === 'r') {
                    // 💡 [규격 무결성 가드] 조상 노드에 fld(슬라이드 번호/날짜 필드), defRPr, endParaRPr 등이 있으면 a:ln 주입 시 OpenXML 파손이 발생하므로 안전하게 건너뜁니다.
                    let parentNode = el.parentNode;
                    let isIllegalAncestor = false;
                    while (parentNode && parentNode.nodeType === 1) {
                        const tag = (parentNode.tagName || parentNode.nodeName || '').toLowerCase();
                        const cleanTag = tag.includes(':') ? tag.split(':').pop() : tag;
                        if (['fld', 'defrpr', 'endpararpr', 'buclr', 'bufont', 'busz', 'ph'].includes(cleanTag)) {
                            isIllegalAncestor = true;
                            break;
                        }
                        parentNode = parentNode.parentNode;
                    }
                    if (isIllegalAncestor) continue;

                    let rPr = null;
                    const childNodes = el.childNodes;
                    for (let j = 0; j < childNodes.length; j++) {
                        const child = childNodes[j];
                        if (child.nodeType === 1) {
                            const childLocalName = child.localName || child.tagName.split(':').pop();
                            if (childLocalName === 'rPr') {
                                rPr = child;
                                break;
                            }
                        }
                    }
                    if (!rPr) {
                        rPr = xmlDoc.createElementNS(nsA, 'a:rPr');
                        if (el.firstChild) {
                            el.insertBefore(rPr, el.firstChild);
                        } else {
                            el.appendChild(rPr);
                        }
                    }
                    
                    // 💡 [선 무결성 검사] 기존 a:ln 이 존재하는 경우 확인
                    let existingLn = null;
                    for (let j = 0; j < rPr.childNodes.length; j++) {
                        const child = rPr.childNodes[j];
                        if (child.nodeType === 1) {
                            const childLocalName = child.localName || child.tagName.split(':').pop();
                            if (childLocalName === 'ln') {
                                existingLn = child;
                                break;
                            }
                        }
                    }
                    
                    if (existingLn) {
                        // 💡 <a:noFill/>이 들어있거나, 유효한 채우기(solidFill/gradFill 등)가 없는 더미 선인 경우 제거하고 옵션 D 윤곽선으로 교체
                        const hasNoFill = Array.from(existingLn.childNodes).some(n => n.nodeType === 1 && (n.localName === 'noFill' || n.nodeName.endsWith(':noFill')));
                        const hasValidFill = Array.from(existingLn.childNodes).some(n => n.nodeType === 1 && ['solidFill', 'gradFill', 'pattFill'].includes(n.localName || n.nodeName.split(':').pop()));
                        
                        if (hasNoFill || !hasValidFill) {
                            rPr.removeChild(existingLn);
                        } else {
                            // 이미 유효한 사용자 정의 선이 있는 경우에만 보존
                            continue;
                        }
                    }

                    // 💡 그룹 도형 및 표 내부 텍스트 포함 옵션 D 윤곽선 디자인 주입 (흰색 실선, 0.75pt, 투명도 100%)
                    // 💡 [XSD 규격 완전 준수] a:prstDash 포함 - 미포함 시 표 셀 내부에서 OpenXML 복구 팝업 유발
                    const ln = xmlDoc.createElementNS(nsA, 'a:ln');
                    ln.setAttribute('w', '9525');
                    ln.setAttribute('cmpd', 'sng');

                    const solidFill = xmlDoc.createElementNS(nsA, 'a:solidFill');
                    const srgbClr = xmlDoc.createElementNS(nsA, 'a:srgbClr');
                    srgbClr.setAttribute('val', 'FFFFFF');

                    const alpha = xmlDoc.createElementNS(nsA, 'a:alpha');
                    alpha.setAttribute('val', '0');

                    const prstDash = xmlDoc.createElementNS(nsA, 'a:prstDash');
                    prstDash.setAttribute('val', 'solid');

                    srgbClr.appendChild(alpha);
                    solidFill.appendChild(srgbClr);
                    ln.appendChild(solidFill);
                    ln.appendChild(prstDash);
                    
                    if (rPr.firstChild) {
                        rPr.insertBefore(ln, rPr.firstChild);
                    } else {
                        rPr.appendChild(ln);
                    }

                    designChanged = true;
                    fileChanged = true;
                    hasChanges = true;
                }
            }
        }

        if (designChanged) {
            totalReplacedTextDesigns++;
        }
        
        // [신규] 대체 텍스트 일괄 제거 로직
        if (clearAltText) {
            const allNodes = xmlDoc.getElementsByTagName('*');
            const cNvPrElements = [];
            for (let i = 0; i < allNodes.length; i++) {
                const node = allNodes[i];
                if (node.nodeType === 1) {
                    const localName = node.localName || node.tagName.split(':').pop();
                    if (localName === 'cNvPr') {
                        cNvPrElements.push(node);
                    }
                }
            }
            
            let altTextChanged = false;
            cNvPrElements.forEach(el => {
                if (el.hasAttribute('descr')) {
                    el.removeAttribute('descr');
                    altTextChanged = true;
                }
                if (el.hasAttribute('title')) {
                    el.removeAttribute('title');
                    altTextChanged = true;
                }
                // XML 네임스페이스 속성 및 접두어가 붙은 대체 텍스트(descr, title) 완전 소거 폴백
                const attrs = Array.from(el.attributes);
                attrs.forEach(attr => {
                    const localAttrName = attr.localName || attr.name.split(':').pop();
                    if (localAttrName === 'descr' || localAttrName === 'title') {
                        el.removeAttribute(attr.name);
                        if (attr.namespaceURI) {
                            el.removeAttributeNS(attr.namespaceURI, localAttrName);
                        }
                        altTextChanged = true;
                    }
                });
            });
            
            if (altTextChanged) {
                fileChanged = true;
                hasChanges = true;
            }
        }
        
        // 💡 1단계: DOM 수정사항이 있을 때만 문자열로 직렬화
        if (fileChanged) {
            slideXmlStr = serializer.serializeToString(xmlDoc);
        }

            // 💡 [옵션 E: 테이블 디자인 및 헤더/첫열 가공] DOM 기반 규격 100% 준수 안전 파이프라인
            if (applyTableDesign && isActualSlide) {
                const allTbls = Array.from(xmlDoc.getElementsByTagNameNS('*', 'tbl'))
                    .concat(Array.from(xmlDoc.getElementsByTagName('a:tbl')))
                    .concat(Array.from(xmlDoc.getElementsByTagName('tbl')));
                const tables = Array.from(new Set(allTbls));

                if (tables.length > 0) {
                    const useHeaderStyle = Boolean(applyFirstRowHeaderStyle);
                    const useColStyle = Boolean(applyFirstColHeaderStyle);
                    const headerSzVal = String(Math.round((parseFloat(tableHeaderFontSize) || 11) * 100));
                    const firstColSzVal = String(Math.round((parseFloat(tableFirstColFontSize) || 10) * 100));
                    const bodySzVal = String(Math.round((parseFloat(tableBodyFontSize) || 10) * 100));
                    
                    for (let t = 0; t < tables.length; t++) {
                        totalTablesCount++;
                        
                        const tbl = tables[t];

                        // 💡 [표 자체 스타일(tableStyleId) 무력화] 원본 PPT 템플릿의 표에 PowerPoint 내장
                        // 표 스타일(첫 행 강조/줄무늬 밴드 등)이 걸려 있으면, 아래에서 셀마다 직접 지정하는
                        // 테두리/배경색과 시각적으로 충돌하여 PowerPoint에서 우리가 지정한 색이 무시된
                        // 것처럼 보일 수 있다. firstRow/bandRow 등 자동서식 플래그를 모두 끄고 표 스타일을
                        // "스타일 없음, 표 눈금"으로 교체해, 셀 직접 지정 서식만 그대로 렌더링되도록 한다.
                        const tblPrList = Array.from(tbl.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'tblPr' || node.tagName.endsWith(':tblPr')));
                        const tblPr = tblPrList[0];
                        if (tblPr) {
                            ['firstRow', 'firstCol', 'lastRow', 'lastCol', 'bandRow', 'bandCol'].forEach(attr => {
                                tblPr.setAttribute(attr, '0');
                            });
                            const styleIdList = Array.from(tblPr.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'tableStyleId' || node.tagName.endsWith(':tableStyleId')));
                            styleIdList.forEach(node => {
                                node.textContent = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'; // PowerPoint 내장 "스타일 없음, 표 눈금" ID
                            });
                        }

                        const rows = Array.from(tbl.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'tr' || node.tagName.endsWith(':tr')));
                        const isSingleRow = (rows.length === 1);
                        // 💡 1개 행으로 된 표이고 제외 옵션이 활성화된 경우 첫 행 특별 포맷팅 제외
                        const effectiveUseHeaderStyle = useHeaderStyle && (!isSingleRow || !excludeSingleRowHeaderStyle);
                        if (effectiveUseHeaderStyle) totalHeaderRowsApplied++;

                        for (let rowIdx = 0; rowIdx < rows.length; rowIdx++) {
                            const tr = rows[rowIdx];
                            const isFirstRow = (rowIdx === 0);

                            // 첫 행(헤더) 특별 포맷팅 시 행 높이가 0.9cm(324000 EMU)를 초과하면 0.9cm로 제한
                            if (isFirstRow && effectiveUseHeaderStyle) {
                                const MAX_HEADER_ROW_HEIGHT_EMU = 324000; // 0.9cm = 0.9 * 360000 EMU
                                const currentTrH = parseInt(tr.getAttribute('h') || '0', 10);
                                if (currentTrH > MAX_HEADER_ROW_HEIGHT_EMU) {
                                    tr.setAttribute('h', String(MAX_HEADER_ROW_HEIGHT_EMU));
                                }
                            }

                            const cells = Array.from(tr.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'tc' || node.tagName.endsWith(':tc')));
                            
                            for (let c = 0; c < cells.length; c++) {
                                const tc = cells[c];
                                if (tc.getAttribute('hMerge') === '1' || tc.getAttribute('vMerge') === '1') continue;
                                
                                const isFirstCol = (c === 0);
                                const isFirstColBody = (isFirstCol && rowIdx > 0);
                                
                                let tcPrList = Array.from(tc.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'tcPr' || node.tagName.endsWith(':tcPr')));
                                let tcPr = tcPrList[0];
                                if (!tcPr) {
                                    tcPr = xmlDoc.createElementNS(nsA, 'a:tcPr');
                                    if (tc.firstChild) tc.insertBefore(tcPr, tc.firstChild);
                                    else tc.appendChild(tcPr);
                                }
                                tcPr.setAttribute('anchor', 'ctr');
                                
                                // 1단계: 테두리 4개(lnL, lnR, lnT, lnB) 완전 재구성 (본문 회색 7F7F7F 0.5pt = 6350)
                                // 💡 1행(헤더): "열과 열 사이의 내부 세로선"만 흰색(#FFFFFF), 외곽선 및 2행과의 경계(하단선)는 회색(#7F7F7F)
                                // 💡 2행 이하: 모든 내부/외부 가로선 및 세로선이 100% 빠짐없이 회색(#7F7F7F)으로 적용됩니다.
                                const isLastCol = (c === cells.length - 1);
                                if (applyTableDesign || (isFirstRow && effectiveUseHeaderStyle) || (isFirstColBody && applyFirstColHeaderStyle)) {
                                    // 1-1. tcPr 내부의 기존 모든 테두리 노드(lnL, lnR, lnT, lnB, lnTlToBr, lnBlToTr) 완전 제거
                                    const borderTagNames = ['lnL', 'lnR', 'lnT', 'lnB', 'lnTlToBr', 'lnBlToTr'];
                                    const oldBorders = Array.from(tcPr.childNodes).filter(node => 
                                        node.nodeType === 1 && borderTagNames.some(tag => node.localName === tag || node.tagName.endsWith(':' + tag))
                                    );
                                    oldBorders.forEach(b => tcPr.removeChild(b));

                                    // 1-2. XSD 스키마 순서(lnL -> lnR -> lnT -> lnB)에 맞추어 4개 테두리 노드를 새롭게 생성
                                    const borderSides = ['lnL', 'lnR', 'lnT', 'lnB'];
                                    const firstNonBorderNode = tcPr.firstChild;
                                    borderSides.forEach(side => {
                                        let borderColor = '7F7F7F';
                                        if (isFirstRow && effectiveUseHeaderStyle) {
                                            const isInnerVertical = (side === 'lnL' && !isFirstCol) || (side === 'lnR' && !isLastCol);
                                            borderColor = isInnerVertical ? 'FFFFFF' : '7F7F7F';
                                        }

                                        const ln = xmlDoc.createElementNS(nsA, `a:${side}`);
                                        ln.setAttribute('w', '6350');
                                        ln.setAttribute('cmpd', 'sng');

                                        const sf = xmlDoc.createElementNS(nsA, 'a:solidFill');
                                        const clr = xmlDoc.createElementNS(nsA, 'a:srgbClr');
                                        clr.setAttribute('val', borderColor);
                                        sf.appendChild(clr);
                                        ln.appendChild(sf);

                                        if (firstNonBorderNode) {
                                            tcPr.insertBefore(ln, firstNonBorderNode);
                                        } else {
                                            tcPr.appendChild(ln);
                                        }
                                    });
                                }
                                
                                // 2단계: 첫 행 헤더 배경색 (#0072BA) 및 흰색 텍스트 포맷팅
                                if (isFirstRow && effectiveUseHeaderStyle) {
                                    const oldFills = Array.from(tcPr.childNodes).filter(node => node.nodeType === 1 && ['noFill', 'solidFill', 'gradFill', 'pattFill', 'blipFill'].includes(node.localName || node.tagName.split(':').pop()));
                                    oldFills.forEach(sf => tcPr.removeChild(sf));
                                    
                                    const bgFill = xmlDoc.createElementNS(nsA, 'a:solidFill');
                                    const bgClr = xmlDoc.createElementNS(nsA, 'a:srgbClr');
                                    bgClr.setAttribute('val', '0072BA');
                                    bgFill.appendChild(bgClr);
                                    tcPr.appendChild(bgFill);
                                    
                                    const paragraphs = Array.from(tc.getElementsByTagName('a:p')).concat(Array.from(tc.getElementsByTagName('p')));
                                    const uniqueParagraphs = Array.from(new Set(paragraphs));

                                    for (let pIdx = 0; pIdx < uniqueParagraphs.length; pIdx++) {
                                        const p = uniqueParagraphs[pIdx];
                                        let pPrList = Array.from(p.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'pPr' || node.tagName.endsWith(':pPr')));
                                        let pPr = pPrList[0];
                                        if (!pPr) {
                                            pPr = xmlDoc.createElementNS(nsA, 'a:pPr');
                                            if (p.firstChild) p.insertBefore(pPr, p.firstChild);
                                            else p.appendChild(pPr);
                                        }
                                        pPr.setAttribute('algn', 'ctr');
                                        
                                        // defRPr에도 순백색(FFFFFF) 주입
                                        let defRPrList = Array.from(pPr.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'defRPr' || node.tagName.endsWith(':defRPr')));
                                        let defRPr = defRPrList[0];
                                        if (!defRPr) {
                                            defRPr = xmlDoc.createElementNS(nsA, 'a:defRPr');
                                            pPr.appendChild(defRPr);
                                        }
                                        defRPr.setAttribute('sz', headerSzVal);
                                        defRPr.setAttribute('b', '1');
                                        const oldDefFills = Array.from(defRPr.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'solidFill' || node.tagName.endsWith(':solidFill')));
                                        oldDefFills.forEach(f => defRPr.removeChild(f));
                                        const defFill = xmlDoc.createElementNS(nsA, 'a:solidFill');
                                        const defClr = xmlDoc.createElementNS(nsA, 'a:srgbClr');
                                        defClr.setAttribute('val', 'FFFFFF');
                                        defFill.appendChild(defClr);
                                        if (defRPr.firstChild) defRPr.insertBefore(defFill, defRPr.firstChild);
                                        else defRPr.appendChild(defFill);

                                        // a:r 및 a:fld 순회
                                        const runs = Array.from(p.getElementsByTagName('a:r'))
                                            .concat(Array.from(p.getElementsByTagName('r')))
                                            .concat(Array.from(p.getElementsByTagName('a:fld')))
                                            .concat(Array.from(p.getElementsByTagName('fld')));
                                        const uniqueRuns = Array.from(new Set(runs));

                                        for (let rIdx = 0; rIdx < uniqueRuns.length; rIdx++) {
                                            const r = uniqueRuns[rIdx];
                                            let rPrList = Array.from(r.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'rPr' || node.tagName.endsWith(':rPr')));
                                            let rPr = rPrList[0];
                                            if (!rPr) {
                                                rPr = xmlDoc.createElementNS(nsA, 'a:rPr');
                                                if (r.firstChild) r.insertBefore(rPr, r.firstChild);
                                                else r.appendChild(rPr);
                                            }
                                            rPr.setAttribute('sz', headerSzVal);
                                            rPr.setAttribute('b', '1');
                                            
                                            // 💡 1. 기존 모든 채우기 태그 삭제 후 순백색(FFFFFF)을 rPr 최상단 자식으로 삽입 (XSD 스키마 순서 엄수)
                                            const rFills = Array.from(rPr.childNodes).filter(node => node.nodeType === 1 && ['solidFill', 'schemeClr', 'sysClr', 'gradFill', 'pattFill'].includes(node.localName || node.tagName.split(':').pop()));
                                            rFills.forEach(rf => rPr.removeChild(rf));
                                            
                                            const rFill = xmlDoc.createElementNS(nsA, 'a:solidFill');
                                            const rClr = xmlDoc.createElementNS(nsA, 'a:srgbClr');
                                            rClr.setAttribute('val', 'FFFFFF');
                                            rFill.appendChild(rClr);

                                            // 💡 [XSD 규격 순서 엄수] a:ln(옵션 D 윤곽선)이 이미 존재하면 반드시 그 뒤에
                                            // fill을 삽입해야 합니다. ln보다 앞에 오면 OpenXML 복구 팝업이 발생합니다.
                                            const existingLnForFill = Array.from(rPr.childNodes).find(node => node.nodeType === 1 && (node.localName === 'ln' || node.tagName.endsWith(':ln')));
                                            if (existingLnForFill) {
                                                if (existingLnForFill.nextSibling) rPr.insertBefore(rFill, existingLnForFill.nextSibling);
                                                else rPr.appendChild(rFill);
                                            } else if (rPr.firstChild) {
                                                rPr.insertBefore(rFill, rPr.firstChild);
                                            } else {
                                                rPr.appendChild(rFill);
                                            }

                                            // 💡 2. 첫 행 헤더 폰트에 사용자 지정 "KoPub돋움체 Bold" 명시적 폰트 노드 주입
                                            const fontName = 'KoPub돋움체 Bold';
                                            const oldFonts = Array.from(rPr.childNodes).filter(node => node.nodeType === 1 && ['latin', 'ea', 'cs', 'sym'].includes(node.localName || node.tagName.split(':').pop()));
                                            oldFonts.forEach(f => rPr.removeChild(f));
                                            
                                            ['latin', 'ea', 'cs'].forEach(fontType => {
                                                const fontEl = xmlDoc.createElementNS(nsA, `a:${fontType}`);
                                                fontEl.setAttribute('typeface', fontName);
                                                rPr.appendChild(fontEl);
                                            });
                                        }
                                    }
                                } 
                                // 3단계: 첫 번째 열(2행부터) 배경색 (#F2F2F2) 및 검은색 Bold 텍스트 포맷팅
                                else if (isFirstColBody && useColStyle) {
                                    const oldFills = Array.from(tcPr.childNodes).filter(node => node.nodeType === 1 && ['noFill', 'solidFill', 'gradFill', 'pattFill', 'blipFill'].includes(node.localName || node.tagName.split(':').pop()));
                                    oldFills.forEach(sf => tcPr.removeChild(sf));
                                    
                                    const bgFill = xmlDoc.createElementNS(nsA, 'a:solidFill');
                                    const bgClr = xmlDoc.createElementNS(nsA, 'a:srgbClr');
                                    bgClr.setAttribute('val', 'F2F2F2');
                                    bgFill.appendChild(bgClr);
                                    tcPr.appendChild(bgFill);
                                    
                                    const paragraphs = Array.from(tc.getElementsByTagName('a:p')).concat(Array.from(tc.getElementsByTagName('p')));
                                    const uniqueParagraphs = Array.from(new Set(paragraphs));

                                    for (let pIdx = 0; pIdx < uniqueParagraphs.length; pIdx++) {
                                        const p = uniqueParagraphs[pIdx];
                                        let pPrList = Array.from(p.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'pPr' || node.tagName.endsWith(':pPr')));
                                        let pPr = pPrList[0];
                                        if (!pPr) {
                                            pPr = xmlDoc.createElementNS(nsA, 'a:pPr');
                                            if (p.firstChild) p.insertBefore(pPr, p.firstChild);
                                            else p.appendChild(pPr);
                                        }
                                        pPr.setAttribute('algn', 'ctr');
                                        
                                        // defRPr에도 검은색(000000) 주입
                                        let defRPrList = Array.from(pPr.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'defRPr' || node.tagName.endsWith(':defRPr')));
                                        let defRPr = defRPrList[0];
                                        if (!defRPr) {
                                            defRPr = xmlDoc.createElementNS(nsA, 'a:defRPr');
                                            pPr.appendChild(defRPr);
                                        }
                                        defRPr.setAttribute('sz', firstColSzVal);
                                        defRPr.setAttribute('b', '1');
                                        const oldDefFills = Array.from(defRPr.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'solidFill' || node.tagName.endsWith(':solidFill')));
                                        oldDefFills.forEach(f => defRPr.removeChild(f));
                                        const defFill = xmlDoc.createElementNS(nsA, 'a:solidFill');
                                        const defClr = xmlDoc.createElementNS(nsA, 'a:srgbClr');
                                        defClr.setAttribute('val', '000000');
                                        defFill.appendChild(defClr);
                                        if (defRPr.firstChild) defRPr.insertBefore(defFill, defRPr.firstChild);
                                        else defRPr.appendChild(defFill);

                                        // a:r 및 a:fld 순회
                                        const runs = Array.from(p.getElementsByTagName('a:r'))
                                            .concat(Array.from(p.getElementsByTagName('r')))
                                            .concat(Array.from(p.getElementsByTagName('a:fld')))
                                            .concat(Array.from(p.getElementsByTagName('fld')));
                                        const uniqueRuns = Array.from(new Set(runs));

                                        for (let rIdx = 0; rIdx < uniqueRuns.length; rIdx++) {
                                            const r = uniqueRuns[rIdx];
                                            let rPrList = Array.from(r.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'rPr' || node.tagName.endsWith(':rPr')));
                                            let rPr = rPrList[0];
                                            if (!rPr) {
                                                rPr = xmlDoc.createElementNS(nsA, 'a:rPr');
                                                if (r.firstChild) r.insertBefore(rPr, r.firstChild);
                                                else r.appendChild(rPr);
                                            }
                                            rPr.setAttribute('sz', firstColSzVal);
                                            rPr.setAttribute('b', '1');
                                            
                                            // 💡 1. 기존 모든 채우기 태그 삭제 후 검은색(000000)을 rPr 최상단 자식으로 삽입 (XSD 스키마 순서 엄수)
                                            const rFills = Array.from(rPr.childNodes).filter(node => node.nodeType === 1 && ['solidFill', 'schemeClr', 'sysClr', 'gradFill', 'pattFill'].includes(node.localName || node.tagName.split(':').pop()));
                                            rFills.forEach(rf => rPr.removeChild(rf));
                                            
                                            const rFill = xmlDoc.createElementNS(nsA, 'a:solidFill');
                                            const rClr = xmlDoc.createElementNS(nsA, 'a:srgbClr');
                                            rClr.setAttribute('val', '000000');
                                            rFill.appendChild(rClr);

                                            // 💡 [XSD 규격 순서 엄수] a:ln(옵션 D 윤곽선)이 이미 존재하면 반드시 그 뒤에
                                            // fill을 삽입해야 합니다. ln보다 앞에 오면 OpenXML 복구 팝업이 발생합니다.
                                            const existingLnForFill = Array.from(rPr.childNodes).find(node => node.nodeType === 1 && (node.localName === 'ln' || node.tagName.endsWith(':ln')));
                                            if (existingLnForFill) {
                                                if (existingLnForFill.nextSibling) rPr.insertBefore(rFill, existingLnForFill.nextSibling);
                                                else rPr.appendChild(rFill);
                                            } else if (rPr.firstChild) {
                                                rPr.insertBefore(rFill, rPr.firstChild);
                                            } else {
                                                rPr.appendChild(rFill);
                                            }

                                            // 💡 2. 첫 열 폰트에 "KoPub돋움체 Bold" 명시적 폰트 노드 주입
                                            const fontName = 'KoPub돋움체 Bold';
                                            const oldFonts = Array.from(rPr.childNodes).filter(node => node.nodeType === 1 && ['latin', 'ea', 'cs', 'sym'].includes(node.localName || node.tagName.split(':').pop()));
                                            oldFonts.forEach(f => rPr.removeChild(f));
                                            
                                            ['latin', 'ea', 'cs'].forEach(fontType => {
                                                const fontEl = xmlDoc.createElementNS(nsA, `a:${fontType}`);
                                                fontEl.setAttribute('typeface', fontName);
                                                rPr.appendChild(fontEl);
                                            });
                                        }
                                    }
                                }
                                // 4단계: [신규] 표 본문(2행 이상 & 2열 이상) 데이터 셀 가독성 폰트 크기 및 서식 최적화!
                                // 표의 사이즈(너비 및 행 높이)는 100% 온전히 유지하면서, 폰트 크기만 10pt 등으로 확대 적용
                                else if (applyTableBodyStyle && ((rowIdx > 0 && (!useColStyle || c > 0)) || (isSingleRow && !effectiveUseHeaderStyle))) {
                                    // 상하 가운데 정렬(anchor="ctr") 및 셀 내부 최적 여백 설정 (좌우 0.1cm=36000, 상하 0.05cm=18000)
                                    tcPr.setAttribute('anchor', 'ctr');
                                    if (!tcPr.getAttribute('marL')) tcPr.setAttribute('marL', '36000');
                                    if (!tcPr.getAttribute('marR')) tcPr.setAttribute('marR', '36000');
                                    if (!tcPr.getAttribute('marT')) tcPr.setAttribute('marT', '18000');
                                    if (!tcPr.getAttribute('marB')) tcPr.setAttribute('marB', '18000');

                                    const bodySzVal = String(Math.round(tableBodyFontSize * 100)); // 기본 1000 (10pt)

                                    const paragraphs = Array.from(tc.getElementsByTagName('a:p')).concat(Array.from(tc.getElementsByTagName('p')));
                                    const uniqueParagraphs = Array.from(new Set(paragraphs));

                                    for (let pIdx = 0; pIdx < uniqueParagraphs.length; pIdx++) {
                                        const p = uniqueParagraphs[pIdx];
                                        let pPrList = Array.from(p.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'pPr' || node.tagName.endsWith(':pPr')));
                                        let pPr = pPrList[0];
                                        if (!pPr) {
                                            pPr = xmlDoc.createElementNS(nsA, 'a:pPr');
                                            if (p.firstChild) p.insertBefore(pPr, p.firstChild);
                                            else p.appendChild(pPr);
                                        }

                                        // defRPr 처리
                                        let defRPrList = Array.from(pPr.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'defRPr' || node.tagName.endsWith(':defRPr')));
                                        let defRPr = defRPrList[0];
                                        if (!defRPr) {
                                            defRPr = xmlDoc.createElementNS(nsA, 'a:defRPr');
                                            pPr.appendChild(defRPr);
                                        }
                                        defRPr.setAttribute('sz', bodySzVal);

                                        // a:r 및 a:fld 순회
                                        const runs = Array.from(p.getElementsByTagName('a:r'))
                                            .concat(Array.from(p.getElementsByTagName('r')))
                                            .concat(Array.from(p.getElementsByTagName('a:fld')))
                                            .concat(Array.from(p.getElementsByTagName('fld')));
                                        const uniqueRuns = Array.from(new Set(runs));

                                        for (let rIdx = 0; rIdx < uniqueRuns.length; rIdx++) {
                                            const r = uniqueRuns[rIdx];
                                            let rPrList = Array.from(r.childNodes).filter(node => node.nodeType === 1 && (node.localName === 'rPr' || node.tagName.endsWith(':rPr')));
                                            let rPr = rPrList[0];
                                            if (!rPr) {
                                                rPr = xmlDoc.createElementNS(nsA, 'a:rPr');
                                                if (r.firstChild) r.insertBefore(rPr, r.firstChild);
                                                else r.appendChild(rPr);
                                            }
                                            rPr.setAttribute('sz', bodySzVal);

                                            // 폰트가 지정되지 않은 경우 기본 KoPub돋움체 Medium 주입
                                            const hasFont = Array.from(rPr.childNodes).some(node => node.nodeType === 1 && ['latin', 'ea', 'cs'].includes(node.localName || node.tagName.split(':').pop()));
                                            if (!hasFont) {
                                                ['latin', 'ea', 'cs'].forEach(fontType => {
                                                    const fontEl = xmlDoc.createElementNS(nsA, `a:${fontType}`);
                                                    fontEl.setAttribute('typeface', 'KoPub돋움체 Medium');
                                                    rPr.appendChild(fontEl);
                                                });
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                    fileChanged = true;
                    hasChanges = true;
                }
            }

            // 💡 [옵션 N: 슬라이드 마스터 서식 기반 자동 다시 설정 (홈 > 다시 설정 기능 100% 구현)]
            if (applyFormatReset && isActualSlide) {
                // 슬라이드가 참조하는 레이아웃 파일 경로 확인
                const slideFileName = slidePath.split('/').pop();
                const relsPath = `ppt/slides/_rels/${slideFileName}.rels`;
                let targetLayoutPath = null;

                if (zip.files[relsPath]) {
                    const relsStr = zip.file(relsPath).asText();
                    const layoutMatch = relsStr.match(/Target="(?:\.\.\/)?slideLayouts\/(slideLayout\d+\.xml)"/i);
                    if (layoutMatch) {
                        targetLayoutPath = `ppt/slideLayouts/${layoutMatch[1]}`;
                    }
                }

                const phDict = (targetLayoutPath && layoutSpecMap[targetLayoutPath]) ? layoutSpecMap[targetLayoutPath] : {};
                const spElements = Array.from(xmlDoc.getElementsByTagNameNS('*', 'sp'));

                spElements.forEach(sp => {
                    const ph = sp.getElementsByTagNameNS('*', 'ph')[0];

                    // ── [케이스 1] 플레이스홀더 개체 ➔ 슬라이드 레이아웃/마스터 서식 1:1 완전 복원 (홈 > 다시 설정 본질) ──
                    if (ph) {
                        const type = ph.getAttribute('type') || 'body';
                        const idx = ph.getAttribute('idx') || '0';
                        const key = `${type}_${idx}`;
                        // 정확한 type+idx 매칭 우선, title에 한해서만 type 단일 폴백 허용 (엉뚱한 body_0 좌표 덮어쓰기 방지)
                        const layoutPh = phDict[key] || (type === 'title' ? Object.values(phDict).find(p => p.type === 'title') : null);

                        if (layoutPh) {
                            // 1) 위치 및 크기 (<a:xfrm>) 복원 (유효한 off/ext가 있고 슬라이드 상단 밖으로 밀리지 않을 때만 적용)
                            if (layoutPh.xfrm) {
                                const lOff = layoutPh.xfrm.getElementsByTagNameNS('*', 'off')[0];
                                const lExt = layoutPh.xfrm.getElementsByTagNameNS('*', 'ext')[0];
                                const lY = lOff ? parseInt(lOff.getAttribute('y') || '-1', 10) : -1;
                                const lCx = lExt ? parseInt(lExt.getAttribute('cx') || '0', 10) : 0;
                                const lCy = lExt ? parseInt(lExt.getAttribute('cy') || '0', 10) : 0;

                                if (lOff && lExt && lCx > 0 && lCy > 0 && lY >= 0) {
                                    let spPr = sp.getElementsByTagNameNS('*', 'spPr')[0];
                                    if (!spPr) {
                                        spPr = xmlDoc.createElementNS('http://schemas.openxmlformats.org/presentationml/2006/main', 'p:spPr');
                                        sp.appendChild(spPr);
                                    }
                                    const sXfrm = spPr.getElementsByTagNameNS('*', 'xfrm')[0];
                                    const sOff = sXfrm ? sXfrm.getElementsByTagNameNS('*', 'off')[0] : null;
                                    const sY = sOff ? parseInt(sOff.getAttribute('y') || '-1', 10) : -1;

                                    // 상단 헤더가 레이아웃 좌표로 인해 슬라이드 최상단 경계(0.2cm 이하)나 기존보다 크게 위로 밀려 잘리는 현상 방지
                                    const wouldClipTop = (sY >= 80000 && lY < 80000) || (sY >= 0 && sY < 1600000 && lY < sY - 120000);
                                    if (!wouldClipTop) {
                                        if (sXfrm) {
                                            spPr.replaceChild(layoutPh.xfrm.cloneNode(true), sXfrm);
                                        } else {
                                            spPr.insertBefore(layoutPh.xfrm.cloneNode(true), spPr.firstChild);
                                        }
                                        fileChanged = true;
                                        hasChanges = true;
                                    }
                                }
                            }

                            // 2) 바디 서식 (<a:bodyPr>) 복원 및 상단 목차 텍스트 맞춤 중간(anchor="ctr") 적용
                            const txBody = sp.getElementsByTagNameNS('*', 'txBody')[0];
                            if (txBody) {
                                const spPrForY = sp.getElementsByTagNameNS('*', 'spPr')[0];
                                const curXfrm = spPrForY ? spPrForY.getElementsByTagNameNS('*', 'xfrm')[0] : null;
                                const curOff = curXfrm ? curXfrm.getElementsByTagNameNS('*', 'off')[0] : null;
                                const curY = curOff ? parseInt(curOff.getAttribute('y') || '9999999', 10) : 9999999;
                                const isHeaderPh = curY < 1600000 || ['title', 'ctrTitle', 'subTitle', 'hdr'].includes(type) || ['10', '11', '12', '13'].includes(idx);

                                let sBodyPr = txBody.getElementsByTagNameNS('*', 'bodyPr')[0];
                                if (layoutPh.bodyPr) {
                                    const clonedBodyPr = layoutPh.bodyPr.cloneNode(true);
                                    if (topHeaderMiddleAlign && isHeaderPh) {
                                        clonedBodyPr.setAttribute('anchor', 'ctr');
                                    }
                                    if (sBodyPr) {
                                        txBody.replaceChild(clonedBodyPr, sBodyPr);
                                    } else {
                                        txBody.insertBefore(clonedBodyPr, txBody.firstChild);
                                    }
                                    fileChanged = true;
                                    hasChanges = true;
                                } else if (sBodyPr && topHeaderMiddleAlign && isHeaderPh) {
                                    if (sBodyPr.getAttribute('anchor') !== 'ctr') {
                                        sBodyPr.setAttribute('anchor', 'ctr');
                                        fileChanged = true;
                                        hasChanges = true;
                                    }
                                }

                                // 3) 단락 서식 (<a:pPr>) 복원 (정렬, 줄간격 등)
                                if (layoutPh.pPr) {
                                    const algn = layoutPh.pPr.getAttribute('algn');
                                    const paragraphs = Array.from(txBody.getElementsByTagNameNS('*', 'p'));
                                    paragraphs.forEach(p => {
                                        let spPrNode = p.getElementsByTagNameNS('*', 'pPr')[0];
                                        if (!spPrNode) {
                                            spPrNode = xmlDoc.createElementNS(nsA, 'a:pPr');
                                            p.insertBefore(spPrNode, p.firstChild);
                                        }
                                        if (algn) spPrNode.setAttribute('algn', algn);
                                        fileChanged = true;
                                        hasChanges = true;
                                    });
                                }

                                // 4) 폰트 런 (<a:rPr>) 서식 복원 (마스터 글꼴, 크기, 굵기, 색상 1:1 완전 동기화 및 로컬 외곽선 제거)
                                if (layoutPh.defRPr) {
                                    const targetSz = layoutPh.defRPr.getAttribute('sz');
                                    const targetB = layoutPh.defRPr.getAttribute('b');
                                    const fillNode = layoutPh.defRPr.getElementsByTagNameNS('*', 'solidFill')[0];
                                    const fontName = layoutPh.fontName || 'KoPub돋움체 Bold';

                                    const runs = Array.from(txBody.getElementsByTagNameNS('*', 'r'));
                                    runs.forEach(r => {
                                        let rPr = r.getElementsByTagNameNS('*', 'rPr')[0];
                                        if (!rPr) {
                                            rPr = xmlDoc.createElementNS(nsA, 'a:rPr');
                                            r.insertBefore(rPr, r.firstChild);
                                        }

                                        // 글꼴 크기 복원
                                        if (targetSz) rPr.setAttribute('sz', targetSz);

                                        // 굵기(Bold) 복원
                                        if (targetB !== null && targetB !== undefined) {
                                            if (targetB === '0') rPr.removeAttribute('b');
                                            else rPr.setAttribute('b', targetB);
                                        } else {
                                            rPr.setAttribute('b', '1');
                                        }

                                        // 글꼴(Typeface) 복원: 기존 맑은 고딕 등 로컬 서식 제거 후 마스터 글꼴 적용
                                        const oldFonts = Array.from(rPr.childNodes).filter(n => n.nodeType === 1 && ['latin', 'ea', 'cs'].includes(n.localName || n.tagName.split(':').pop()));
                                        oldFonts.forEach(n => rPr.removeChild(n));

                                        ['latin', 'ea', 'cs'].forEach(ft => {
                                            const fontEl = xmlDoc.createElementNS(nsA, `a:${ft}`);
                                            fontEl.setAttribute('typeface', fontName);
                                            rPr.appendChild(fontEl);
                                        });

                                        // 글자 색상 복원
                                        if (fillNode) {
                                            const oldFills = Array.from(rPr.childNodes).filter(n => n.nodeType === 1 && ['solidFill', 'schemeClr', 'sysClr', 'gradFill', 'pattFill'].includes(n.localName || n.tagName.split(':').pop()));
                                            oldFills.forEach(n => rPr.removeChild(n));
                                            rPr.insertBefore(fillNode.cloneNode(true), rPr.firstChild);
                                        }

                                        // 로컬 불필요 윤곽선(a:ln) 제거
                                        const oldLns = Array.from(rPr.childNodes).filter(n => n.nodeType === 1 && (n.localName === 'ln' || n.tagName.endsWith(':ln')));
                                        oldLns.forEach(n => rPr.removeChild(n));

                                        fileChanged = true;
                                        hasChanges = true;
                                    });

                                    // endParaRPr 도 동기화
                                    const endParaRPrs = Array.from(txBody.getElementsByTagNameNS('*', 'endParaRPr'));
                                    endParaRPrs.forEach(ep => {
                                        if (targetSz) ep.setAttribute('sz', targetSz);
                                        const oldFonts = Array.from(ep.childNodes).filter(n => n.nodeType === 1 && ['latin', 'ea', 'cs'].includes(n.localName || n.tagName.split(':').pop()));
                                        oldFonts.forEach(n => ep.removeChild(n));
                                        ['latin', 'ea', 'cs'].forEach(ft => {
                                            const fontEl = xmlDoc.createElementNS(nsA, `a:${ft}`);
                                            fontEl.setAttribute('typeface', fontName);
                                            ep.appendChild(fontEl);
                                        });
                                        fileChanged = true;
                                        hasChanges = true;
                                    });
                                }
                            }

                            totalFormatResetCount++;
                        }
                    }
                    // ── [케이스 2] 플레이스홀더가 없는 일반 상단 목차/타이틀 도형 ──
                    else {
                        let yVal = null;
                        const xfrm = sp.getElementsByTagNameNS('*', 'xfrm')[0];
                        if (xfrm) {
                            const off = xfrm.getElementsByTagNameNS('*', 'off')[0];
                            if (off && off.getAttribute('y')) {
                                yVal = parseInt(off.getAttribute('y'), 10);
                            }
                        }

                        let isNamedHeader = false;
                        const cNvPr = sp.getElementsByTagNameNS('*', 'cNvPr')[0];
                        if (cNvPr) {
                            const spName = (cNvPr.getAttribute('name') || '').toLowerCase();
                            if (spName.includes('title') || spName.includes('header') || spName.includes('제목') || spName.includes('목차') || spName.includes('헤더')) {
                                isNamedHeader = true;
                            }
                        }

                        const isTopHeader = (yVal !== null && yVal < 1600000) || (isNamedHeader && (yVal === null || yVal < 2500000));
                        const tNodes = sp.getElementsByTagNameNS('*', 't');
                        const hasText = tNodes.length > 0 && Array.from(tNodes).some(n => (n.textContent || '').trim().length > 0);

                        if (isTopHeader && hasText && topHeaderMiddleAlign) {
                            const txBody = sp.getElementsByTagNameNS('*', 'txBody')[0];
                            if (txBody) {
                                let bodyPr = txBody.getElementsByTagNameNS('*', 'bodyPr')[0];
                                if (!bodyPr) {
                                    bodyPr = xmlDoc.createElementNS(nsA, 'a:bodyPr');
                                    txBody.insertBefore(bodyPr, txBody.firstChild);
                                }
                                if (bodyPr.getAttribute('anchor') !== 'ctr') {
                                    bodyPr.setAttribute('anchor', 'ctr');
                                    totalFormatResetCount++;
                                    fileChanged = true;
                                    hasChanges = true;
                                }
                            }
                        }
                    }
                });
            }

                        // 💡 [옵션 O: 글머리표 첫 줄 내어쓰기 간격 일괄 통일 (기본 0.24CM)]
            if (applyBulletSpacing && isActualSlide) {
                const bulletRes = normalizeBulletHangingIndent(xmlDoc, {
                    indentCm: bulletIndentCm !== undefined ? bulletIndentCm : bulletSpacingCustomVal,
                    removeEmptyParas: removeEmptyParasInBullets,
                    unifyLineSpacing: unifyBulletLineSpacing,
                    lineSpacingVal: bulletLineSpacingVal
                });
                if (bulletRes.totalNormalized > 0 || bulletRes.totalEmptyRemoved > 0) {
                    totalBulletSpacingNormalized += bulletRes.totalNormalized;
                    totalEmptyParasRemoved += bulletRes.totalEmptyRemoved;
                    fileChanged = true;
                    hasChanges = true;
                }
            }

            // 💡 [핵심 수리] DOM 수정사항(테이블 및 헤더 디자인, 서식 재설정)을 최종 slideXmlStr에 재직렬화하여 100% 반영!
            if (fileChanged) {
                slideXmlStr = serializer.serializeToString(xmlDoc);
            }

        // 💡 4단계: 최후에 fileChanged 가 true 일 때 zip.file 갱신!
        if (fileChanged) {
            zip.file(slidePath, slideXmlStr);
        }
    });

    if (clean_vertical_tab) {
        // [2단계 포스트필터] DOM 가공 완료 후 최종 저장 직전에 전수 한 번 더 정제하여 수직 탭 완전 차단
        total_cleaned_vt += clean_all_vertical_tabs(zip);
        totalSpecialCharsCleaned = total_cleaned_vt;
    }

    if (parseErrorFiles.length > 0 && parseErrorFiles.length >= totalSlideCount) {
        throw new Error(`슬라이드 XML 파싱 오류로 파일을 편집할 수 없습니다 (${parseErrorFiles.slice(0, 3).join(', ')}).`);
    }

    let blob;
    try {
        blob = zip.generate({
            type: 'blob',
            mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
        });
    } catch (genErr) {
        console.error('PPTX ZIP 생성 오류:', genErr);
        throw new Error(`수정된 PPTX 파일 생성 중 오류가 발생했습니다: ${genErr.message || '압축 생성 실패'}`);
    }

    // 💡 동적 커스텀 프로퍼티 바인딩으로 파일별 수정 메타데이터 보존
    blob.totalTablesCount = totalTablesCount;
    blob.totalHeaderRowsApplied = totalHeaderRowsApplied;
    blob.hasChanges = hasChanges;
    blob.totalReplacedWords = totalReplacedWords;
    blob.totalReplacedFonts = totalReplacedFonts;
    blob.totalReplacedFontSizes = totalReplacedFontSizes;
    blob.totalReplacedTextDesigns = totalReplacedTextDesigns;
    blob.totalSpecialCharsCleaned = totalSpecialCharsCleaned;
    blob.totalTitleSpacesAdded = totalTitleSpacesAdded;
    blob.totalTextColorReplaced = totalTextColorReplaced;
    blob.totalWordWrapPrevented = totalWordWrapPrevented;
    blob.totalLangFixed = totalLangFixed;
    blob.totalErrFlagsCleared = totalErrFlagsCleared;
    blob.totalNotesDeleted = totalNotesDeleted;
    blob.appliedFirstSlideNum = appliedFirstSlideNum;
    blob.totalSlideCount = totalSlideCount;
    blob.totalFormatResetCount = totalFormatResetCount;
    blob.totalBulletSpacingNormalized = totalBulletSpacingNormalized;
    blob.totalEmptyParasRemoved = totalEmptyParasRemoved;
    blob.totalNumberingFixed = totalNumberingFixed;
    blob.totalTitlePageNumsUpdated = totalTitlePageNumsUpdated;
    blob.docMetadataUpdated = docMetadataUpdated;
    blob.appliedDocMetaTitle = appliedDocMetaTitle;
    blob.appliedDocMetaCreator = appliedDocMetaCreator;
    blob.parseErrorFiles = parseErrorFiles;

    return blob;
}

/**
 * PPT 파일의 모든 슬라이드 객체에 스마트 애니메이션(순차적 나타나기)을 추가합니다.
 * @param {File} pptFile 
 * @param {Object} options { animationType: 'fade' | 'appear' }
 */
/**
 * PPT 파일에 스마트 애니메이션 또는 슬라이드 전환 효과를 추가합니다.
 * @param {File} pptFile 
 * @param {Object} options { animationType: 'fade' | 'appear' | 'transition', perSlideConfigs: Array, useGrouping: boolean }
 */
export async function addSmartAnimationsToPpt(pptFile, options = {}) {
    const { animationType = 'fade', perSlideConfigs = [], useGrouping = false } = options;
    const arrayBuffer = await pptFile.arrayBuffer();
    
    const zip = new JSZip();
    await zip.loadAsync(arrayBuffer);
    
    const slideFiles = Object.keys(zip.files)
        .filter(k => k.startsWith('ppt/slides/slide') && k.endsWith('.xml') && !k.includes('_rels'))
        .sort((a, b) => {
            const numA = parseInt((a.match(/\d+/) || ['0'])[0], 10);
            const numB = parseInt((b.match(/\d+/) || ['0'])[0], 10);
            return numA - numB;
        });

    const parser = new DOMParser();
    const serializer = new XMLSerializer();

    for (let idx = 0; idx < slideFiles.length; idx++) {
        const slidePath = slideFiles[idx];
        const config = perSlideConfigs[idx] || { enabled: true, type: animationType, useGrouping: useGrouping };
        
        const content = await zip.file(slidePath).async('string');
        const xmlDoc = parser.parseFromString(content, 'application/xml');
        const nsP = "http://schemas.openxmlformats.org/presentationml/2006/main";

        // 1. 기존 애니메이션 및 전환 효과 초기화
        const existingTimings = xmlDoc.getElementsByTagNameNS(nsP, 'timing');
        while (existingTimings.length > 0) existingTimings[0].parentNode.removeChild(existingTimings[0]);
        
        const existingTransitions = xmlDoc.getElementsByTagNameNS(nsP, 'transition');
        while (existingTransitions.length > 0) existingTransitions[0].parentNode.removeChild(existingTransitions[0]);

        if (!config.enabled) {
            zip.file(slidePath, serializer.serializeToString(xmlDoc));
            continue;
        }

        const currentType = config.type || animationType;

        // 2. '전환 효과(Transition)' 모드인 경우
        if (currentType === 'transition') {
            const transitionNode = xmlDoc.createElementNS(nsP, 'p:transition');
            transitionNode.setAttribute('dur', '1000');
            const fadeNode = xmlDoc.createElementNS(nsP, 'p:fade');
            transitionNode.appendChild(fadeNode);
            
            // 주입 위치: cSld, clrMapOvr 뒤, timing, extLst 앞
            const timing = xmlDoc.getElementsByTagNameNS(nsP, 'timing')[0];
            const extLst = xmlDoc.getElementsByTagNameNS(nsP, 'extLst')[0];
            const beforeNode = timing || extLst;
            
            if (beforeNode && beforeNode.parentNode === xmlDoc.documentElement) {
                xmlDoc.documentElement.insertBefore(transitionNode, beforeNode);
            } else {
                xmlDoc.documentElement.appendChild(transitionNode);
            }
        } 
        // 3. '객체 애니메이션' 모드인 경우
        else {
            const currentGrouping = config.useGrouping !== undefined ? config.useGrouping : useGrouping;
            const shapesWithPos = [];
            const processElements = (tagName) => {
                const elements = xmlDoc.getElementsByTagNameNS('*', tagName);
                for (let i = 0; i < elements.length; i++) {
                    const el = elements[i];
                    const cNvPr = el.getElementsByTagNameNS('*', 'cNvPr')[0];
                    if (!cNvPr) continue;
                    const id = cNvPr.getAttribute('id');
                    const name = (cNvPr.getAttribute('name') || '').toLowerCase();
                    const off = el.getElementsByTagNameNS('*', 'off')[0];
                    let x = 0, y = 0;
                    if (off) {
                        x = parseInt(off.getAttribute('x') || '0');
                        y = parseInt(off.getAttribute('y') || '0');
                    }
                    if (name.includes('title') || name.includes('header') || name.includes('footer') || 
                        name.includes('number') || name.includes('page') || name.includes('placeholder')) continue;
                    if (y < 1100000) continue;
                    shapesWithPos.push({ id, x, y });
                }
            };

            processElements('sp');
            processElements('pic');
            processElements('graphicFrame');

            if (shapesWithPos.length > 0) {
                shapesWithPos.sort((a, b) => {
                    const yDiff = a.y - b.y;
                    if (Math.abs(yDiff) < 100000) return a.x - b.x;
                    return yDiff;
                });

                const sortedIds = shapesWithPos.map(s => s.id);
                const timingXml = generateTimingXml(sortedIds, currentType, currentGrouping);
                const timingDoc = parser.parseFromString(timingXml, 'application/xml');
                const timingNode = xmlDoc.importNode(timingDoc.documentElement, true);
                
                const extLst = xmlDoc.getElementsByTagNameNS(nsP, 'extLst')[0];
                if (extLst && extLst.parentNode === xmlDoc.documentElement) {
                    xmlDoc.documentElement.insertBefore(timingNode, extLst);
                } else {
                    xmlDoc.documentElement.appendChild(timingNode);
                }
            }
        }
        
        zip.file(slidePath, serializer.serializeToString(xmlDoc));
    }

    const modifiedBlob = await zip.generateAsync({
        type: 'blob',
        mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
    });

    return modifiedBlob;
}

/**
 * OpenXML p:timing 구조 생성
 * @param {Array} shapeIds 
 * @param {string} type 
 * @param {boolean} useGrouping true이면 모든 객체가 한 번의 클릭으로 동시에 나타남
 */
function generateTimingXml(shapeIds, type, useGrouping = false) {
    let nodes = '';
    
    if (useGrouping) {
        // 모든 객체를 하나의 p:par 안에 넣어서 동시에 실행
        let groupChildNodes = '';
        shapeIds.forEach((id, idx) => {
            groupChildNodes += `
                <p:set>
                    <p:cBhvr>
                        <p:cTn id="${idx + 1000}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
                        <p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl>
                        <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                    </p:cBhvr>
                    <p:to><p:str val="visible"/></p:to>
                </p:set>
                <p:anim filter="${type === 'fade' ? 'fade(in)' : 'appear'}" calcmode="lin" transition="in">
                    <p:cBhvr>
                        <p:cTn id="${idx + 2000}" dur="${type === 'fade' ? '500' : '1'}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
                        <p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl>
                    </p:cBhvr>
                </p:anim>`;
        });

        nodes = `
        <p:par>
            <p:cTn id="10" dur="indefinite" fill="hold" nodeType="clickEffect">
                <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                <p:childTnLst>
                    ${groupChildNodes}
                </p:childTnLst>
            </p:cTn>
        </p:par>`;
    } else {
        // 기존: 개체별 순차 실행
        shapeIds.forEach((id, idx) => {
            nodes += `
            <p:par>
                <p:cTn id="${idx + 10}" dur="indefinite" fill="hold" nodeType="clickEffect">
                    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                    <p:childTnLst>
                        <p:set>
                            <p:cBhvr>
                                <p:cTn id="${idx + 1000}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
                                <p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl>
                                <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                            </p:cBhvr>
                            <p:to><p:str val="visible"/></p:to>
                        </p:set>
                        <p:anim filter="${type === 'fade' ? 'fade(in)' : 'appear'}" calcmode="lin" transition="in">
                            <p:cBhvr>
                                <p:cTn id="${idx + 2000}" dur="${type === 'fade' ? '500' : '1'}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
                                <p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl>
                            </p:cBhvr>
                        </p:anim>
                    </p:childTnLst>
                </p:cTn>
            </p:par>`;
        });
    }

    return `
    <p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
        <p:tnLst>
            <p:par>
                <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
                    <p:childTnLst>
                        <p:seq type="nextClick" concurrent="1" nextAc="seek">
                            <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                                <p:childTnLst>
                                    ${nodes}
                                </p:childTnLst>
                            </p:cTn>
                        </p:seq>
                    </p:childTnLst>
                </p:cTn>
            </p:par>
        </p:tnLst>
    </p:timing>`;
}

/**
 * PPT 파일의 슬라이드 개수를 반환합니다.
 */
export async function getPptSlideCount(pptFile) {
    const arrayBuffer = await pptFile.arrayBuffer();
    const zip = new JSZip();
    await zip.loadAsync(arrayBuffer);
    const slideFiles = Object.keys(zip.files).filter(k => k.startsWith('ppt/slides/slide') && k.endsWith('.xml'));
    return slideFiles.length;
}

// ── PPTX 병합 보조: 경로 계산 · 관계(rels) 재매핑 · 마스터 서식 세트 수집 ───────────────
function pptxDirOf(path) {
    const i = path.lastIndexOf('/');
    return i >= 0 ? path.slice(0, i) : '';
}

function pptxResolvePath(fromDir, target) {
    if (target.startsWith('/')) return target.slice(1);
    const parts = fromDir ? fromDir.split('/') : [];
    target.split('/').forEach(seg => {
        if (seg === '..') parts.pop();
        else if (seg && seg !== '.') parts.push(seg);
    });
    return parts.join('/');
}

function pptxRelativePath(fromDir, toPath) {
    const from = fromDir ? fromDir.split('/') : [];
    const to = toPath.split('/');
    let i = 0;
    while (i < from.length && i < to.length - 1 && from[i] === to[i]) i++;
    return [...Array(from.length - i).fill('..'), ...to.slice(i)].join('/');
}

// rels의 각 Target을 (원본 위치 기준) 절대 경로로 풀어 fullPathMap으로 바꾼 뒤 (새 위치 기준) 상대 경로로 다시 쓴다
function remapRelsTargets(relsXml, srcOwnerPath, destOwnerPath, fullPathMap) {
    const srcDir = pptxDirOf(srcOwnerPath);
    const destDir = pptxDirOf(destOwnerPath);
    return relsXml.replace(/<Relationship\b[^>]*\/>/gi, (tag) => {
        if (/TargetMode="External"/i.test(tag)) return tag;
        return tag.replace(/Target="([^"]+)"/i, (m, target) => {
            const full = pptxResolvePath(srcDir, target);
            const mapped = fullPathMap[full];
            if (!mapped) return m;
            return `Target="${pptxRelativePath(destDir, mapped)}"`;
        });
    });
}

function parseRelsTargets(relsXml, ownerPath) {
    const dir = pptxDirOf(ownerPath);
    const rels = [];
    for (const m of (relsXml || '').matchAll(/<Relationship\b[^>]*\/>/gi)) {
        const tag = m[0];
        if (/TargetMode="External"/i.test(tag)) continue;
        const id = (tag.match(/\bId="([^"]+)"/) || [])[1];
        const type = (tag.match(/\bType="([^"]+)"/) || [])[1] || '';
        const target = (tag.match(/\bTarget="([^"]+)"/) || [])[1];
        if (id && target) rels.push({ id, type, full: pptxResolvePath(dir, target) });
    }
    return rels;
}

function fnv1aHash(bytes, seed = 0x811c9dc5) {
    let h = seed >>> 0;
    for (let i = 0; i < bytes.length; i++) {
        h ^= bytes[i];
        h = Math.imul(h, 0x01000193) >>> 0;
    }
    return h;
}

const relsPathOf = (partPath) => `${pptxDirOf(partPath)}/_rels/${partPath.split('/').pop()}.rels`;

// 파일 안의 슬라이드 마스터별 서식 세트(마스터 + 레이아웃 + 테마 + 이미지)와 내용 지문
async function collectMasterSets(zip) {
    const masterPaths = Object.keys(zip.files)
        .filter(f => /^ppt\/slideMasters\/slideMaster\d+\.xml$/i.test(f))
        .sort((a, b) => parseInt(a.match(/(\d+)\.xml$/)[1], 10) - parseInt(b.match(/(\d+)\.xml$/)[1], 10));
    const encoder = new TextEncoder();
    const sets = [];
    for (const masterPath of masterPaths) {
        const masterXml = await zip.file(masterPath).async('text');
        const masterRelsXml = await zip.file(relsPathOf(masterPath))?.async('text') || '';
        const masterRels = parseRelsTargets(masterRelsXml, masterPath);
        const ridToPath = new Map(masterRels.map(r => [r.id, r.full]));
        const layoutPaths = [];
        for (const m of masterXml.matchAll(/<p:sldLayoutId\b[^>]*\br:id="([^"]+)"/gi)) {
            const lp = ridToPath.get(m[1]);
            if (lp && zip.file(lp)) layoutPaths.push(lp);
        }

        let hash = fnv1aHash(encoder.encode(masterXml + masterRelsXml));
        const hashPart = async (path) => {
            const f = zip.file(path);
            if (!f) return;
            hash = fnv1aHash(await f.async('uint8array'), hash);
        };
        const partsToHash = new Set(masterRels.filter(r => !/slideLayout$/.test(r.type)).map(r => r.full));
        for (const lp of layoutPaths) {
            await hashPart(lp);
            const lRelsXml = await zip.file(relsPathOf(lp))?.async('text') || '';
            hash = fnv1aHash(encoder.encode(lRelsXml), hash);
            parseRelsTargets(lRelsXml, lp).filter(r => !/slideMaster$/.test(r.type)).forEach(r => partsToHash.add(r.full));
        }
        for (const part of Array.from(partsToHash).sort()) await hashPart(part);

        sets.push({ masterPath, layoutPaths, signature: `${layoutPaths.length}:${hash.toString(16)}` });
    }
    return sets;
}

/**
 * 여러 개의 PPTX Blob/File을 순서대로 하나의 단일 PPTX 파일로 병합(Merge)합니다.
 * 이미지(media), 차트(charts), 스마트아트 다이어그램(diagrams), 드로잉(drawings), OLE 임베딩(embeddings) 등
 * 모든 하위 종속 리소스를 완벽하게 격리 복제 및 재참조 매핑하여 OpenXML 손상 및 복구 팝업 없이 결합합니다.
 * @param {Array<Blob|File>} pptFilesArray 병합할 PPTX 파일 또는 Blob 목록
 * @returns {Promise<Blob>} 하나의 파일로 병합된 PPTX Blob
 */
export async function mergeMultiplePptx(pptFilesArray) {
    if (!pptFilesArray || pptFilesArray.length === 0) {
        throw new Error('병합할 PPT 파일이 없습니다.');
    }
    if (pptFilesArray.length === 1) {
        return pptFilesArray[0];
    }

    // 1. 첫 번째 PPT 파일을 베이스(마스터 구조)로 로드
    const baseZip = new JSZip();
    await baseZip.loadAsync(await pptFilesArray[0].arrayBuffer());

    let presXml = await baseZip.file('ppt/presentation.xml')?.async('text');
    let presRelsXml = await baseZip.file('ppt/_rels/presentation.xml.rels')?.async('text');
    let ctXml = await baseZip.file('[Content_Types].xml')?.async('text');

    if (!presXml || !presRelsXml || !ctXml) {
        throw new Error('첫 번째 PPT 파일의 내부 OpenXML 구조가 올바르지 않습니다.');
    }

    // 베이스의 기본 슬라이드 레이아웃 경로 파악 (폴백용)
    let defaultLayoutTarget = '../slideLayouts/slideLayout1.xml';
    const firstSlideRels = await baseZip.file('ppt/slides/_rels/slide1.xml.rels')?.async('text');
    if (firstSlideRels) {
        const layoutMatch = firstSlideRels.match(/Target="([^"]*slideLayout[^"]*)"/i);
        if (layoutMatch) {
            defaultLayoutTarget = layoutMatch[1];
        }
    }

    // 베이스에 존재하는 슬라이드 레이아웃 파일 집합
    const existingLayouts = new Set(
        Object.keys(baseZip.files)
            .filter(f => f.startsWith('ppt/slideLayouts/slideLayout') && f.endsWith('.xml'))
            .map(f => {
                const name = f.split('/').pop();
                return `../slideLayouts/${name}`;
            })
    );

    // 베이스의 슬라이드 파일들 목록 및 총 개수 파악
    const baseSlideFiles = Object.keys(baseZip.files)
        .filter(f => f.match(/^ppt\/slides\/slide\d+\.xml$/i));
    // 새 슬라이드 파일 번호는 기존 최대 번호 다음부터 (삭제 이력으로 번호가 비어 있으면 개수 기준 번호가 기존 슬라이드를 덮어씀)
    let currentSlideCount = baseSlideFiles.reduce((max, f) => Math.max(max, parseInt(f.match(/slide(\d+)\.xml$/i)[1], 10)), 0);
    let totalSlideCount = baseSlideFiles.length;

    // 최대 rId 번호 추출
    let maxRidNum = 100;
    const ridMatches = presRelsXml.matchAll(/Id="rId(\d+)"/g);
    for (const m of ridMatches) {
        const n = parseInt(m[1], 10);
        if (n > maxRidNum) maxRidNum = n;
    }

    // 최대 sldId 번호 추출
    let maxSldIdNum = 255;
    const sldIdMatches = presXml.matchAll(/<p:sldId[^>]*\bid="(\d+)"/gi);
    for (const m of sldIdMatches) {
        const n = parseInt(m[1], 10);
        if (n >= 256 && n > maxSldIdNum) maxSldIdNum = n;
    }

    let newSldIdEntries = '';
    let newPresRelsEntries = '';
    let newCtOverrides = '';
    let newMasterIdEntries = '';

    // 슬라이드 마스터·레이아웃 ID는 프레젠테이션 전체에서 고유해야 함 (2147483648 이상)
    let maxMasterLayoutId = 2147483647;
    const bumpIds = (xml) => {
        for (const m of xml.matchAll(/<p:(?:sldMasterId|sldLayoutId)\b[^>]*\bid="(\d+)"/gi)) {
            const n = parseInt(m[1], 10);
            if (n > maxMasterLayoutId) maxMasterLayoutId = n;
        }
    };
    bumpIds(presXml);
    for (const mp of Object.keys(baseZip.files).filter(f => /^ppt\/slideMasters\/slideMaster\d+\.xml$/i.test(f))) {
        bumpIds(await baseZip.file(mp).async('text'));
    }
    const nextPartNumber = (dir, prefix) => {
        let max = 0;
        const re = new RegExp(`^ppt/${dir}/${prefix}(\\d+)\\.xml$`, 'i');
        Object.keys(baseZip.files).forEach(f => {
            const m = f.match(re);
            if (m) max = Math.max(max, parseInt(m[1], 10));
        });
        return max + 1;
    };

    // 서식(마스터+레이아웃+테마)이 완전히 같은 세트는 하나만 두고 재사용 (지문 → 병합본의 마스터/레이아웃 경로)
    const masterSetBySignature = new Map();
    for (const set of await collectMasterSets(baseZip)) {
        if (!masterSetBySignature.has(set.signature)) {
            masterSetBySignature.set(set.signature, { masterPath: set.masterPath, layoutPaths: set.layoutPaths });
        }
    }

    // 2. 2번째 파일부터 순회하며 슬라이드 및 모든 종속 리소스 복사
    for (let fileIdx = 1; fileIdx < pptFilesArray.length; fileIdx++) {
        const srcZip = new JSZip();
        await srcZip.loadAsync(await pptFilesArray[fileIdx].arrayBuffer());
        const srcCtXml = await srcZip.file('[Content_Types].xml')?.async('text') || '';

        // [Content_Types].xml의 Default 확장자들 중 베이스에 없는 항목 추가
        const defaultExtMatches = srcCtXml.matchAll(/<Default\s+([^>]*?)Extension="([^"]+)"([^>]*?)\/>/gi);
        for (const defMatch of defaultExtMatches) {
            const ext = defMatch[2];
            if (!ctXml.includes(`Extension="${ext}"`) && !newCtOverrides.includes(`Extension="${ext}"`)) {
                newCtOverrides += defMatch[0];
            }
        }

        // 종속 리소스 복사 목록 (media, charts, diagrams, drawings, embeddings, tags, theme)
        // 충돌 방지를 위해 리소스 파일명에 f{fileIdx}_ 접두어를 붙임
        const resourcePrefix = `f${fileIdx}_`;
        const pathRenameMap = {};
        const fullPathMap = {}; // 원본 절대경로 → 병합본 절대경로

        const srcFileKeys = Object.keys(srcZip.files);
        const resourceCategories = ['ppt/media/', 'ppt/charts/', 'ppt/diagrams/', 'ppt/drawings/', 'ppt/embeddings/', 'ppt/tags/', 'ppt/theme/'];

        for (const srcKey of srcFileKeys) {
            if (srcZip.files[srcKey].dir) continue;

            for (const cat of resourceCategories) {
                if (srcKey.startsWith(cat)) {
                    const relativeInsideCat = srcKey.substring(cat.length);
                    let targetKey = '';

                    if (relativeInsideCat.startsWith('_rels/')) {
                        const baseFileName = relativeInsideCat.substring(6);
                        targetKey = `${cat}_rels/${resourcePrefix}${baseFileName}`;
                    } else {
                        targetKey = `${cat}${resourcePrefix}${relativeInsideCat}`;
                    }

                    if (srcKey.endsWith('.rels') || srcKey.endsWith('.xml')) {
                        let fileText = await srcZip.file(srcKey).async('text');
                        fileText = fileText.replace(/(\.\.\/(?:media|charts|diagrams|drawings|embeddings|tags|theme)\/)([^"'\s>]+)/g, (match, dir, fname) => {
                            return `${dir}${resourcePrefix}${fname}`;
                        });
                        baseZip.file(targetKey, fileText);
                    } else {
                        const binData = await srcZip.file(srcKey).async('uint8array');
                        baseZip.file(targetKey, binData);
                    }

                    const overrideRegex = new RegExp(`<Override\\s+[^>]*?PartName="/${srcKey.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*?\\/>`, 'i');
                    const overrideMatch = srcCtXml.match(overrideRegex);
                    if (overrideMatch) {
                        const newOverride = overrideMatch[0].replace(`PartName="/${srcKey}"`, `PartName="/${targetKey}"`);
                        if (!ctXml.includes(newOverride) && !newCtOverrides.includes(newOverride)) {
                            newCtOverrides += newOverride;
                        }
                    }

                    fullPathMap[srcKey] = targetKey;
                    const simpleCategoryName = cat.replace('ppt/', '');
                    pathRenameMap[`../${simpleCategoryName}${relativeInsideCat}`] = `../${simpleCategoryName}${resourcePrefix}${relativeInsideCat}`;
                    pathRenameMap[`${simpleCategoryName}${relativeInsideCat}`] = `${simpleCategoryName}${resourcePrefix}${relativeInsideCat}`;
                    // 동일 디렉토리 내 상대경로 매핑 (예: chart rels 내부의 style1.xml, colors1.xml 등)
                    if (!relativeInsideCat.includes('/')) {
                        pathRenameMap[`Target="${relativeInsideCat}"`] = `Target="${resourcePrefix}${relativeInsideCat}"`;
                    }
                    break;
                }
            }
        }

        // 복사된 차트/다이어그램의 _rels 파일 내부의 동일 디렉토리 및 상대경로 타깃 2차 보정
        const copiedRelsFiles = Object.keys(baseZip.files).filter(k => k.startsWith(`ppt/charts/_rels/${resourcePrefix}`) || k.startsWith(`ppt/diagrams/_rels/${resourcePrefix}`));
        for (const relsKey of copiedRelsFiles) {
            let relsContent = await baseZip.file(relsKey)?.async('text');
            if (relsContent) {
                for (const [oldTarget, newTarget] of Object.entries(pathRenameMap)) {
                    relsContent = relsContent.replaceAll(oldTarget, newTarget);
                }
                baseZip.file(relsKey, relsContent);
            }
        }

        // 원본 서식 유지: 소스 파일의 슬라이드 마스터·레이아웃을 함께 가져온다.
        // (레이아웃을 가져오지 않으면 슬라이드가 베이스의 같은 번호 레이아웃에 붙어 상단 경로·제목 개체 틀이
        //  마스터 본문 서식(글머리표·큰 글씨)으로 깨지고, 하단 'Ⅲ- <#>'·장 구분도 베이스 것으로 바뀐다)
        const layoutPathMap = {}; // 원본 레이아웃 절대경로 → 병합본 레이아웃 절대경로
        for (const set of await collectMasterSets(srcZip)) {
            const reuse = masterSetBySignature.get(set.signature);
            if (reuse && reuse.layoutPaths.length === set.layoutPaths.length) {
                set.layoutPaths.forEach((lp, i) => { layoutPathMap[lp] = reuse.layoutPaths[i]; });
                continue;
            }

            const newMasterPath = `ppt/slideMasters/slideMaster${nextPartNumber('slideMasters', 'slideMaster')}.xml`;
            const masterMap = { ...fullPathMap, [set.masterPath]: newMasterPath };
            const newLayoutPaths = [];
            let layoutNum = nextPartNumber('slideLayouts', 'slideLayout');
            set.layoutPaths.forEach(lp => {
                const np = `ppt/slideLayouts/slideLayout${layoutNum++}.xml`;
                masterMap[lp] = np;
                layoutPathMap[lp] = np;
                newLayoutPaths.push(np);
            });

            for (let i = 0; i < set.layoutPaths.length; i++) {
                const lp = set.layoutPaths[i];
                const np = newLayoutPaths[i];
                baseZip.file(np, await srcZip.file(lp).async('uint8array'));
                const lRels = await srcZip.file(relsPathOf(lp))?.async('text');
                if (lRels) baseZip.file(relsPathOf(np), remapRelsTargets(lRels, lp, np, masterMap));
                newCtOverrides += `<Override PartName="/${np}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>`;
            }

            let masterXml = await srcZip.file(set.masterPath).async('text');
            masterXml = masterXml.replace(/(<p:sldLayoutId\b[^>]*\bid=")(\d+)(")/gi, (m, a, _id, b) => `${a}${++maxMasterLayoutId}${b}`);
            baseZip.file(newMasterPath, masterXml);
            const mRels = await srcZip.file(relsPathOf(set.masterPath))?.async('text');
            if (mRels) baseZip.file(relsPathOf(newMasterPath), remapRelsTargets(mRels, set.masterPath, newMasterPath, masterMap));
            newCtOverrides += `<Override PartName="/${newMasterPath}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>`;

            maxRidNum++;
            const masterRid = `rId${maxRidNum}`;
            newMasterIdEntries += `<p:sldMasterId id="${++maxMasterLayoutId}" r:id="${masterRid}"/>`;
            newPresRelsEntries += `<Relationship Id="${masterRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="${newMasterPath.replace('ppt/', '')}"/>`;

            masterSetBySignature.set(set.signature, { masterPath: newMasterPath, layoutPaths: newLayoutPaths });
        }

        // 소스 파일의 슬라이드를 화면 표시 순서(presentation.xml sldIdLst)대로 가져온다
        const srcPresXml = await srcZip.file('ppt/presentation.xml')?.async('text') || '';
        const srcPresRels = parseRelsTargets(await srcZip.file('ppt/_rels/presentation.xml.rels')?.async('text') || '', 'ppt/presentation.xml');
        const srcRidToPath = new Map(srcPresRels.map(r => [r.id, r.full]));
        const srcSlideFiles = [];
        for (const m of srcPresXml.matchAll(/<p:sldId\b[^>]*\br:id="([^"]+)"/gi)) {
            const path = srcRidToPath.get(m[1]);
            if (path && srcZip.file(path) && !srcSlideFiles.includes(path)) srcSlideFiles.push(path);
        }
        if (srcSlideFiles.length === 0) {
            Object.keys(srcZip.files)
                .filter(f => f.match(/^ppt\/slides\/slide\d+\.xml$/i))
                .sort((a, b) => parseInt(a.match(/slide(\d+)\.xml/i)[1], 10) - parseInt(b.match(/slide(\d+)\.xml/i)[1], 10))
                .forEach(f => srcSlideFiles.push(f));
        }

        // 슬라이드 복제 및 관계 매핑
        for (const srcSlidePath of srcSlideFiles) {
            currentSlideCount++;
            totalSlideCount++;
            maxRidNum++;
            maxSldIdNum++;

            const newSlideFileName = `slide${currentSlideCount}.xml`;
            const newSlidePath = `ppt/slides/${newSlideFileName}`;
            const newRelsPath = `ppt/slides/_rels/${newSlideFileName}.rels`;
            const newRid = `rId${maxRidNum}`;
            const newSldId = maxSldIdNum;

            let slideXml = await srcZip.file(srcSlidePath).async('text');
            const srcRelsPath = srcSlidePath.replace('ppt/slides/', 'ppt/slides/_rels/') + '.rels';
            const srcRelsFile = srcZip.file(srcRelsPath);

            if (srcRelsFile) {
                let relsXml = await srcRelsFile.async('text');

                // 1) 모든 종속 리소스 경로(차트, 다이어그램, 이미지, 임베딩 등) 리네이밍 적용
                for (const [oldTarget, newTarget] of Object.entries(pathRenameMap)) {
                    relsXml = relsXml.replaceAll(oldTarget, newTarget);
                }

                // 2) 레이아웃 참조를 함께 가져온 원본 레이아웃으로 연결 (없으면 베이스 기본 레이아웃)
                relsXml = relsXml.replace(/Target="([^"]*slideLayout\d*\.xml)"/gi, (match, target) => {
                    const srcLayoutFull = pptxResolvePath('ppt/slides', target);
                    const mapped = layoutPathMap[srcLayoutFull];
                    if (mapped) return `Target="${pptxRelativePath('ppt/slides', mapped)}"`;
                    if (existingLayouts.has(target)) return `Target="${target}"`;
                    return `Target="${defaultLayoutTarget}"`;
                });

                // 3) 슬라이드 노트, 코멘트 등 단독 참조 관계 정리
                relsXml = relsXml.replace(/<Relationship [^>]*Type="[^"]*(notesSlide|comments|commentsExtended)[^"]*"[^>]*\/>\s*/gi, '');

                baseZip.file(newRelsPath, relsXml);
            }

            baseZip.file(newSlidePath, slideXml);

            newSldIdEntries += `<p:sldId id="${newSldId}" r:id="${newRid}"/>`;
            newPresRelsEntries += `<Relationship Id="${newRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/${newSlideFileName}"/>`;
            newCtOverrides += `<Override PartName="/${newSlidePath}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
        }
    }

    // 3. 베이스 프레젠테이션 메타데이터 최종 반영
    // 1) presentation.xml
    if (presXml.includes('</p:sldIdLst>')) {
        presXml = presXml.replace('</p:sldIdLst>', `${newSldIdEntries}</p:sldIdLst>`);
    } else if (presXml.includes('<p:sldIdLst/>')) {
        presXml = presXml.replace('<p:sldIdLst/>', `<p:sldIdLst>${newSldIdEntries}</p:sldIdLst>`);
    } else {
        presXml = presXml.replace('</p:presentation>', `<p:sldIdLst>${newSldIdEntries}</p:sldIdLst></p:presentation>`);
    }
    if (newMasterIdEntries) {
        if (presXml.includes('</p:sldMasterIdLst>')) {
            presXml = presXml.replace('</p:sldMasterIdLst>', `${newMasterIdEntries}</p:sldMasterIdLst>`);
        } else {
            presXml = presXml.replace(/(<p:presentation\b[^>]*>)/, `$1<p:sldMasterIdLst>${newMasterIdEntries}</p:sldMasterIdLst>`);
        }
    }
    baseZip.file('ppt/presentation.xml', presXml);

    // 2) ppt/_rels/presentation.xml.rels
    presRelsXml = presRelsXml.replace('</Relationships>', `${newPresRelsEntries}</Relationships>`);
    baseZip.file('ppt/_rels/presentation.xml.rels', presRelsXml);

    // 3) [Content_Types].xml
    ctXml = ctXml.replace('</Types>', `${newCtOverrides}</Types>`);
    baseZip.file('[Content_Types].xml', ctXml);

    // 4) docProps/app.xml
    const appXml = await baseZip.file('docProps/app.xml')?.async('text');
    if (appXml) {
        const updatedAppXml = appXml.replace(/<Slides>\d+<\/Slides>/, `<Slides>${totalSlideCount}</Slides>`);
        baseZip.file('docProps/app.xml', updatedAppXml);
    }

    // 4. 통합 PPTX 생성
    const mergedBlob = await baseZip.generateAsync({
        type: 'blob',
        mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
    });

    return mergedBlob;
}


