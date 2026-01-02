/**
 * @file script.js
 * @description NHHSA 디자인이 적용된 PPTX 처리 로직
 */

document.addEventListener('DOMContentLoaded', () => {
    // DOM 요소 가져오기 및 Null 체크 (Defensive Coding)
    const els = {
        dropZone: document.getElementById('drop-zone'),
        fileInput: document.getElementById('file-input'),
        statusArea: document.getElementById('status-area'),
        fileList: document.getElementById('file-list'),
        clearListBtn: document.getElementById('clear-list-btn')
    };

    // 필수 요소 누락 시 실행 중단
    for (const key in els) {
        if (!els[key]) {
            console.error(`Critical Error: DOM element '${key}' not found.`);
            return;
        }
    }

    // 설정값
    const CONFIG = {
        MAX_FILES: 5,
        MAX_SIZE_MB: 50
    };

    // 이벤트 리스너 초기화
    function init() {
        els.dropZone.addEventListener('click', () => els.fileInput.click());

        els.fileInput.addEventListener('change', (e) => {
            if (e.target.files) {
                handleFiles(Array.from(e.target.files));
                els.fileInput.value = '';
            }
        });

        els.dropZone.addEventListener('dragover', (e) => {
            e.preventDefault();
            els.dropZone.classList.add('dragover');
        });

        els.dropZone.addEventListener('dragleave', () => els.dropZone.classList.remove('dragover'));

        els.dropZone.addEventListener('drop', (e) => {
            e.preventDefault();
            els.dropZone.classList.remove('dragover');
            if (e.dataTransfer && e.dataTransfer.files.length > 0) {
                handleFiles(Array.from(e.dataTransfer.files));
            }
        });

        els.clearListBtn.addEventListener('click', () => {
            els.fileList.innerHTML = '';
            els.statusArea.classList.add('hidden');
        });
    }

    /**
     * 파일 처리 메인 로직
     */
    async function handleFiles(files) {
        const validFiles = files.filter(f => f.name.toLowerCase().endsWith('.pptx'));

        if (validFiles.length === 0) {
            alert('처리할 수 있는 .pptx 파일이 없습니다.');
            return;
        }

        if (validFiles.length > CONFIG.MAX_FILES) {
            alert(`최대 ${CONFIG.MAX_FILES}개 파일까지만 동시에 처리가 가능합니다.`);
            validFiles.length = CONFIG.MAX_FILES;
        }

        els.statusArea.classList.remove('hidden');

        // UI 생성 (Slide-up 애니메이션 적용)
        const fileItems = validFiles.map((file, index) => createListItem(file, index));

        // 순차 처리
        for (let i = 0; i < validFiles.length; i++) {
            const file = validFiles[i];
            const uiItem = fileItems[i];

            if (file.size > CONFIG.MAX_SIZE_MB * 1024 * 1024) {
                updateStatus(uiItem, 'error', `용량 초과 (${CONFIG.MAX_SIZE_MB}MB)`);
                continue;
            }

            try {
                updateStatus(uiItem, 'processing', '분석 중...');
                
                await renderPptxToHtml(file);
                const imagesData = await convertSlidesToImagesData();
                const zipBlob = generateZip(imagesData);
                
                enableDownload(uiItem, zipBlob, file.name);
                
            } catch (error) {
                console.error('File processing error:', error);
                let msg = '변환 실패';
                if (error.message && error.message.includes('password')) msg = '암호 걸린 파일';
                updateStatus(uiItem, 'error', msg);
            } finally {
                // jQuery 의존성: PPTXjs 렌더링 영역 초기화
                if (typeof $ !== 'undefined') {
                    $("#pptx-render-stage").html('');
                }
            }
        }
    }

    function createListItem(file, index) {
        const li = document.createElement('li');
        li.className = 'file-item slide-up-item';
        li.style.animationDelay = `${index * 0.1}s`; // 순차적 애니메이션
        
        const id = 'file-' + Date.now() + Math.random().toString(36).substr(2, 9);
        li.id = id;

        li.innerHTML = `
            <div class="file-info">
                <i class="fas fa-file-powerpoint file-icon"></i>
                <div class="file-details">
                    <div class="file-name" title="${file.name}">${file.name}</div>
                    <div class="file-status">대기 중...</div>
                </div>
            </div>
            <button class="download-zip-btn disabled">
                <i class="fas fa-hourglass-start"></i> 대기
            </button>
        `;
        
        els.fileList.appendChild(li);
        return li;
    }

    function updateStatus(li, type, message) {
        if (!li) return;
        const statusDiv = li.querySelector('.file-status');
        const btn = li.querySelector('.download-zip-btn');

        if (type === 'processing') {
            statusDiv.innerHTML = `<span style="color:var(--teal-3)"><div class="spinner-mini"></div> ${message}</span>`;
            btn.innerHTML = `<i class="fas fa-cog fa-spin"></i> 변환 중`;
        } else if (type === 'error') {
            statusDiv.innerHTML = `<span style="color:#e74c3c"><i class="fas fa-exclamation-circle"></i> ${message}</span>`;
            btn.innerHTML = `<i class="fas fa-times"></i> 실패`;
            btn.classList.add('error');
        } else if (type === 'done') {
            statusDiv.innerHTML = `<span style="color:var(--teal-3); font-weight:600;"><i class="fas fa-check"></i> 완료</span>`;
        }
    }

    // PPTXjs 라이브러리 활용 (jQuery 의존성 필수)
    function renderPptxToHtml(file) {
        return new Promise((resolve, reject) => {
            if (typeof $ === 'undefined' || !$.fn.pptxToHtml) {
                reject(new Error('PPTXjs 라이브러리가 로드되지 않았습니다.'));
                return;
            }

            $("#pptx-render-stage").html('');

            const fileReader = new FileReader();
            fileReader.onload = function(e) {
                try {
                    $("#pptx-render-stage").pptxToHtml({
                        pptxFileUrl: e.target.result,
                        slideMode: false,
                        keyBoardShortCut: false,
                        mediaProcess: true,
                        jsZipV2: false,
                        slideModeConfig: { first: 1, nav: false, showPlayPauseBtn: false }
                    });

                    // 렌더링 완료 폴링 체크
                    let attempts = 0;
                    const checkRender = setInterval(() => {
                        attempts++;
                        const slides = document.querySelectorAll('#pptx-render-stage .slide');
                        if (slides.length > 0) {
                            clearInterval(checkRender);
                            setTimeout(resolve, 800); // 렌더링 안정화 대기
                        } else if (attempts > 100) {
                            clearInterval(checkRender);
                            reject(new Error("렌더링 타임아웃"));
                        }
                    }, 100);
                } catch (err) {
                    reject(err);
                }
            };
            fileReader.onerror = reject;
            fileReader.readAsDataURL(file);
        });
    }

    async function convertSlidesToImagesData() {
        const slides = document.querySelectorAll('#pptx-render-stage .slide');
        if (!slides || slides.length === 0) throw new Error('변환할 슬라이드가 없습니다.');

        const dataList = [];
        const options = { scale: 1.5, useCORS: true, backgroundColor: "#ffffff" };

        for (let i = 0; i < slides.length; i++) {
            try {
                // html2canvas 비동기 처리
                const canvas = await html2canvas(slides[i], options);
                const content = canvas.toDataURL('image/png').split(',')[1];
                dataList.push({ name: `slide_${i + 1}.png`, data: content });
                
                // UI Freezing 방지
                await new Promise(r => setTimeout(r, 20)); 
            } catch (err) {
                console.error(`Slide ${i+1} conversion failed`, err);
            }
        }
        return dataList;
    }

    function generateZip(imagesData) {
        if (typeof JSZip === 'undefined') throw new Error("JSZip 라이브러리 로드 실패");
        
        const zip = new JSZip();
        const folder = zip.folder("slides");
        
        imagesData.forEach(item => {
            folder.file(item.name, item.data, { base64: true });
        });

        return zip.generate({ type: "blob" });
    }

    function enableDownload(li, blob, originalFileName) {
        if (!li) return;
        updateStatus(li, 'done', '변환 완료');
        
        const btn = li.querySelector('.download-zip-btn');
        if (btn) {
            btn.classList.remove('disabled');
            btn.innerHTML = `<i class="fas fa-download"></i> ZIP 받기`;
            
            const zipName = originalFileName.replace(/\.pptx$/i, '') + '_slides.zip';
            const url = URL.createObjectURL(blob);
            
            // 클로저를 피하기 위해 핸들러 재정의 대신 onclick 프로퍼티 사용
            btn.onclick = (e) => {
                e.preventDefault();
                const a = document.createElement('a');
                a.href = url;
                a.download = zipName;
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                // 메모리 해제는 바로 하지 않고 브라우저 GC에 맡김 (사용자 재클릭 가능성)
            };
        }
    }

    // 앱 실행
    init();
});