// 全局状态
let currentFileId = null;
let slidesData = [];
let slideTypes = [];
let availableTypes = [];
let downloadUrl = null;

// DOM 元素
const uploadSection = document.getElementById('uploadSection');
const annotationSection = document.getElementById('annotationSection');
const resultSection = document.getElementById('resultSection');
const uploadBox = document.getElementById('uploadBox');
const fileInput = document.getElementById('fileInput');
const selectFileBtn = document.getElementById('selectFileBtn');
const uploadProgress = document.getElementById('uploadProgress');
const progressFill = document.getElementById('progressFill');
const progressText = document.getElementById('progressText');
const slidesContainer = document.getElementById('slidesContainer');
const totalSlidesSpan = document.getElementById('totalSlides');
const beautifyBtn = document.getElementById('beautifyBtn');
const backBtn = document.getElementById('backBtn');
const downloadBtn = document.getElementById('downloadBtn');
const newFileBtn = document.getElementById('newFileBtn');
const loadingOverlay = document.getElementById('loadingOverlay');
const loadingText = document.getElementById('loadingText');

// 全局变量 - 大纲数据
let outlineData = null;

// 初始化
document.addEventListener('DOMContentLoaded', () => {
    loadAvailableTypes();
    setupEventListeners();
    setupModeSwitch();
});

// 获取可用的模板类型
async function loadAvailableTypes() {
    try {
        const response = await fetch('/api/template-types');
        const data = await response.json();
        availableTypes = data.types;
    } catch (error) {
        console.error('加载模板类型失败:', error);
        availableTypes = ['Title', 'Content (No Imagery)', 'Ending'];
    }
}

// 设置事件监听
function setupEventListeners() {
    // 文件选择
    if (selectFileBtn) {
        selectFileBtn.addEventListener('click', (e) => {
            console.log('按钮被点击了');
            e.preventDefault();
            e.stopPropagation();
            if (fileInput) {
                fileInput.click();
                console.log('触发文件选择');
            }
        });
    }
    if (fileInput) {
        fileInput.addEventListener('change', handleFileSelect);
    }

    // 拖拽上传
    uploadBox.addEventListener('dragover', (e) => {
        e.preventDefault();
        uploadBox.classList.add('drag-over');
    });

    uploadBox.addEventListener('dragleave', () => {
        uploadBox.classList.remove('drag-over');
    });

    uploadBox.addEventListener('drop', (e) => {
        e.preventDefault();
        uploadBox.classList.remove('drag-over');
        const file = e.dataTransfer.files[0];
        if (file && file.name.endsWith('.pptx')) {
            uploadFile(file);
        } else {
            alert('请上传 .pptx 格式的文件');
        }
    });

    // 按钮事件
    beautifyBtn.addEventListener('click', handleBeautify);
    backBtn.addEventListener('click', resetToUpload);
    downloadBtn.addEventListener('click', handleDownload);
    newFileBtn.addEventListener('click', resetToUpload);
    
    // 文本生成模式的按钮
    const generateOutlineBtn = document.getElementById('generateOutlineBtn');
    const regenerateBtn = document.getElementById('regenerateBtn');
    const generatePPTBtn = document.getElementById('generatePPTBtn');
    
    if (generateOutlineBtn) {
        generateOutlineBtn.addEventListener('click', handleGenerateOutline);
    }
    if (regenerateBtn) {
        regenerateBtn.addEventListener('click', handleGenerateOutline);
    }
    if (generatePPTBtn) {
        generatePPTBtn.addEventListener('click', handleGeneratePPT);
    }
}

// 模式切换
function setupModeSwitch() {
    const modeBtns = document.querySelectorAll('.mode-btn');
    const uploadSection = document.getElementById('uploadSection');
    const generateSection = document.getElementById('generateSection');
    const annotationSection = document.getElementById('annotationSection');
    const resultSection = document.getElementById('resultSection');
    const stepsUpload = document.getElementById('stepsUpload');
    const stepsGenerate = document.getElementById('stepsGenerate');
    
    modeBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            const mode = btn.dataset.mode;
            
            // 更新按钮状态
            modeBtns.forEach(b => b.classList.remove('active'));
            btn.classList.add('active');
            
            // 切换显示内容
            if (mode === 'upload') {
                uploadSection.style.display = 'block';
                generateSection.style.display = 'none';
                annotationSection.style.display = 'none';
                resultSection.style.display = 'none';
                stepsUpload.style.display = 'flex';
                stepsGenerate.style.display = 'none';
            } else if (mode === 'generate') {
                uploadSection.style.display = 'none';
                generateSection.style.display = 'block';
                annotationSection.style.display = 'none';
                resultSection.style.display = 'none';
                stepsUpload.style.display = 'none';
                stepsGenerate.style.display = 'flex';
            }
        });
    });
}

// 生成大纲
async function handleGenerateOutline() {
    const topicInput = document.getElementById('topicInput');
    const topic = topicInput.value.trim();
    
    if (!topic) {
        alert('请输入主题内容');
        return;
    }
    
    showLoading('AI 正在生成 PPT 大纲...');
    
    try {
        const response = await fetch('/api/generate-outline', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify({ topic: topic })
        });
        
        if (!response.ok) {
            throw new Error('生成大纲失败');
        }
        
        const data = await response.json();
        outlineData = data.outline;
        
        hideLoading();
        displayOutline(outlineData);
        
    } catch (error) {
        hideLoading();
        console.error('生成大纲错误:', error);
        alert('生成大纲失败，请重试');
    }
}

// 显示大纲
function displayOutline(outline) {
    const outlinePreview = document.getElementById('outlinePreview');
    const outlineContent = document.getElementById('outlineContent');
    
    outlineContent.innerHTML = '';
    
    outline.forEach((slide, index) => {
        const slideDiv = document.createElement('div');
        slideDiv.className = 'outline-slide';
        slideDiv.innerHTML = `
            <div class="outline-slide-header">
                <span class="outline-slide-number">第 ${index + 1} 页</span>
                <span class="outline-slide-type">${slide.type}</span>
            </div>
            <div class="outline-slide-content">${slide.content}</div>
        `;
        outlineContent.appendChild(slideDiv);
    });
    
    outlinePreview.style.display = 'block';
}

// 从大纲生成 PPT
async function handleGeneratePPT() {
    if (!outlineData) {
        alert('请先生成大纲');
        return;
    }
    
    showLoading('正在生成 PPT...');
    
    try {
        const response = await fetch('/api/generate-from-outline', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify({ outline: outlineData })
        });
        
        if (!response.ok) {
            throw new Error('生成 PPT 失败');
        }
        
        const data = await response.json();
        downloadUrl = data.download_url;
        
        hideLoading();
        showResultSection();
        
    } catch (error) {
        hideLoading();
        console.error('生成 PPT 错误:', error);
        alert('生成 PPT 失败，请重试');
    }
}

// 处理文件选择
function handleFileSelect(e) {
    const file = e.target.files[0];
    if (file) {
        uploadFile(file);
    }
}

// 上传文件
async function uploadFile(file) {
    // 显示进度
    uploadBox.style.display = 'none';
    uploadProgress.style.display = 'block';
    
    const formData = new FormData();
    formData.append('file', file);

    try {
        progressText.textContent = '上传中...';
        progressFill.style.width = '30%';

        const response = await fetch('/api/upload', {
            method: 'POST',
            body: formData
        });

        if (!response.ok) {
            throw new Error('上传失败');
        }

        const data = await response.json();
        currentFileId = data.file_id;
        slidesData = data.slides;

        progressFill.style.width = '100%';
        progressText.textContent = '上传成功！';

        // 延迟后显示标注界面
        setTimeout(() => {
            showAnnotationSection();
        }, 500);

    } catch (error) {
        console.error('上传错误:', error);
        alert('上传失败，请重试');
        resetToUpload();
    }
}

// 显示标注界面
function showAnnotationSection() {
    // 更新步骤
    updateStep(2);

    // 隐藏上传区域
    uploadSection.style.display = 'none';
    annotationSection.style.display = 'block';

    // 显示幻灯片总数
    totalSlidesSpan.textContent = slidesData.length;

    // 生成幻灯片卡片
    slidesContainer.innerHTML = '';
    slidesData.forEach((slide, index) => {
        const card = createSlideCard(slide, index);
        slidesContainer.appendChild(card);
    });
}

// 创建幻灯片卡片
function createSlideCard(slide, index) {
    const card = document.createElement('div');
    card.className = 'slide-card';

    const defaultType = guessSlideType(slide, index, slidesData.length);

    card.innerHTML = `
        <div class="slide-header">
            <div class="slide-number">第 ${index + 1} 页</div>
            <div class="slide-stats">
                📝 ${slide.textbox_count} 个文本框 | 🖼️ ${slide.image_count} 张图片
            </div>
        </div>
        <div class="slide-preview" data-preview-index="${index}">
            <img src="/api/preview/${currentFileId}/${index}" 
                 alt="幻灯片 ${index + 1}" 
                 onerror="this.style.display='none'">
        </div>
        <div class="slide-text-preview">${slide.text_preview}</div>
        <select class="slide-type-select" data-index="${index}">
            ${availableTypes.map(type => 
                `<option value="${type}" ${type === defaultType ? 'selected' : ''}>${type}</option>`
            ).join('')}
        </select>
    `;

    // 添加点击放大功能
    const previewDiv = card.querySelector('.slide-preview');
    previewDiv.addEventListener('click', () => openPreviewModal(index));

    return card;
}

// 打开预览放大模态框
function openPreviewModal(slideIndex) {
    const modal = document.getElementById('previewModal');
    const modalImg = document.getElementById('previewModalImg');
    
    modalImg.src = `/api/preview/${currentFileId}/${slideIndex}`;
    modal.classList.add('active');
}

// 关闭预览放大模态框
document.addEventListener('DOMContentLoaded', () => {
    const modal = document.getElementById('previewModal');
    if (modal) {
        modal.addEventListener('click', () => {
            modal.classList.remove('active');
        });
    }
});

// 智能猜测幻灯片类型
function guessSlideType(slide, index, totalSlides) {
    // 第一页通常是标题页
    if (index === 0) {
        return 'Title';
    }
    
    // 最后一页通常是结束页
    if (index === totalSlides - 1) {
        return 'Ending';
    }

    // 有图片的内容页
    if (slide.image_count > 0) {
        return 'Content (Imagery)';
    }

    // 文本多的可能是数据页
    if (slide.textbox_count > 5) {
        return 'Data/Highlight';
    }

    // 默认无图内容页
    return 'Content (No Imagery)';
}

// 开始美化
async function handleBeautify() {
    // 收集所有幻灯片的类型标注
    const selects = document.querySelectorAll('.slide-type-select');
    slideTypes = Array.from(selects).map(select => ({
        index: parseInt(select.dataset.index),
        type: select.value
    }));

    // 显示加载动画
    showLoading('正在美化 PPT，请稍候...');

    try {
        const response = await fetch('/api/beautify', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify({
                file_id: currentFileId,
                slide_types: slideTypes
            })
        });

        if (!response.ok) {
            throw new Error('美化失败');
        }

        const data = await response.json();
        downloadUrl = data.download_url;

        hideLoading();
        showResultSection();

    } catch (error) {
        hideLoading();
        console.error('美化错误:', error);
        alert('美化失败，请重试');
    }
}

// 显示结果界面
function showResultSection() {
    updateStep(3);
    annotationSection.style.display = 'none';
    resultSection.style.display = 'block';
}

// 下载文件
function handleDownload() {
    if (downloadUrl) {
        window.location.href = downloadUrl;
    }
}

// 重置到上传界面
function resetToUpload() {
    updateStep(1);
    uploadSection.style.display = 'block';
    annotationSection.style.display = 'none';
    resultSection.style.display = 'none';
    uploadBox.style.display = 'block';
    uploadProgress.style.display = 'none';
    progressFill.style.width = '0%';
    fileInput.value = '';
    currentFileId = null;
    slidesData = [];
    slideTypes = [];
    downloadUrl = null;
}

// 更新步骤指示器
function updateStep(stepNumber) {
    document.querySelectorAll('.step').forEach(step => {
        const stepNum = parseInt(step.dataset.step);
        if (stepNum === stepNumber) {
            step.classList.add('active');
        } else {
            step.classList.remove('active');
        }
    });
}

// 显示加载动画
function showLoading(message = '处理中...') {
    loadingText.textContent = message;
    loadingOverlay.style.display = 'flex';
}

// 隐藏加载动画
function hideLoading() {
    loadingOverlay.style.display = 'none';
}
