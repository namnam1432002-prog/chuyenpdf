import React, { useState, useRef } from 'react';
import JSZip from 'jszip';
import { Upload, Play, Download, Trash2, Copy, Settings, Swords, ExternalLink } from 'lucide-react';

const optionRegex = /^\s*(#)?\s*([A-Da-d])[\.\)]\s*(.*)$/;

async function parseWordToHtmlString(file: File): Promise<string> {
  const arrayBuffer = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(arrayBuffer);

  const imageRelMap = new Map<string, string>();
  const relsContent = await zip.file('word/_rels/document.xml.rels')?.async('string');
  if (relsContent) {
    const relPattern = /Id="(rId\d+)"[^>]*Target="([^"]+)"/g;
    let match: RegExpExecArray | null;
    while ((match = relPattern.exec(relsContent)) !== null) {
      const rId = match[1];
      const target = match[2];
      if (target.includes('media/')) {
        const filename = target.split('/').pop() || '';
        imageRelMap.set(rId, filename);
      }
    }
  }

  const images = new Map<string, string>();
  for (const [path, zipEntry] of Object.entries(zip.files)) {
    if (path.startsWith('word/media/') && !zipEntry.dir) {
      const filename = path.split('/').pop() || '';
      const data = await zipEntry.async('base64');
      const ext = filename.split('.').pop()?.toLowerCase() || '';
      const contentTypes: { [key: string]: string } = {
        png: 'image/png',
        jpg: 'image/jpeg',
        jpeg: 'image/jpeg',
        gif: 'image/gif',
        webp: 'image/webp',
        bmp: 'image/bmp',
        svg: 'image/svg+xml'
      };
      const contentType = contentTypes[ext] || 'image/png';
      const dataUri = `data:${contentType};base64,${data}`;
      
      let rId = '';
      for (const [rid, fname] of imageRelMap.entries()) {
        if (fname === filename) {
          rId = rid;
          break;
        }
      }
      if (rId) {
        images.set(rId, dataUri);
      }
    }
  }

  const documentXml = await zip.file('word/document.xml')?.async('string');
  if (!documentXml) throw new Error('Không tìm thấy document.xml trong file Word');

  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(documentXml, 'application/xml');

  const paragraphs: string[] = [];
  const pElements = xmlDoc.getElementsByTagName('w:p');

  for (let i = 0; i < pElements.length; i++) {
    const p = pElements[i];
    let pText = '';
    let hasUnderline = false;
    const runs = p.getElementsByTagName('w:r');

    for (let j = 0; j < runs.length; j++) {
      const run = runs[j];
      
      let runText = '';
      const wTextNodes = run.getElementsByTagName('w:t');
      for (let k = 0; k < wTextNodes.length; k++) runText += wTextNodes[k].textContent || '';

      const mTextNodes = run.getElementsByTagName('m:t');
      for (let k = 0; k < mTextNodes.length; k++) runText += mTextNodes[k].textContent || '';

      const instrNodes = run.getElementsByTagName('w:instrText');
      for (let k = 0; k < instrNodes.length; k++) runText += instrNodes[k].textContent || '';

      const brs = run.getElementsByTagName('w:br');
      if (brs.length > 0) runText += '\n'.repeat(brs.length);

      const rPr = run.getElementsByTagName('w:rPr')[0];
      const isUnderlined = rPr ? rPr.getElementsByTagName('w:u').length > 0 : false;
      if (isUnderlined && runText.trim()) {
        hasUnderline = true;
      }

      pText += runText;

      const imageRIds: string[] = [];
      const blips = run.getElementsByTagName('a:blip');
      for (let k = 0; k < blips.length; k++) {
        const embed = blips[k].getAttribute('r:embed');
        if (embed) imageRIds.push(embed);
      }

      const vImageData = run.getElementsByTagName('v:imagedata');
      for (let k = 0; k < vImageData.length; k++) {
        const rid = vImageData[k].getAttribute('r:id') || vImageData[k].getAttribute('o:relid');
        if (rid) imageRIds.push(rid);
      }

      const drawings = run.getElementsByTagName('w:drawing');
      for (let k = 0; k < drawings.length; k++) {
        const innerBlips = drawings[k].getElementsByTagName('a:blip');
        for (let l = 0; l < innerBlips.length; l++) {
          const embed = innerBlips[l].getAttribute('r:embed');
          if (embed && !imageRIds.includes(embed)) imageRIds.push(embed);
        }
      }

      for (const rId of imageRIds) {
        const dataUri = images.get(rId);
        if (dataUri) {
          pText += `\n<img src="${dataUri}" style="max-width: 100%; max-height: 200px; display: inline-block; margin: 4px 0;" />\n`;
        }
      }
    }

    pText = pText.normalize('NFC');
    pText = pText.replace(/\\\[([\s\S]*?)\\\]/g, '$$$1$$');
    pText = pText.replace(/\\\(([\s\S]*?)\\\)/g, '$$$1$$');
    pText = pText.replace(/\\begin\{align\*?\}/g, '\\begin{aligned}');
    pText = pText.replace(/\\end\{align\*?\}/g, '\\end{aligned}');
    
    // Markdown underline format: [X]{.underline}
    const markdownUnderlinePattern = /\[([A-Da-d])\]\{\.underline\}/g;
    let mdMatch: RegExpExecArray | null;
    while ((mdMatch = markdownUnderlinePattern.exec(pText)) !== null) {
      hasUnderline = true;
    }
    pText = pText.replace(/\[([A-Da-d])\]\{\.underline\}/g, '$1');

    if (pText.trim() || pText.includes('<img')) {
      let finalPara = pText.trim();
      if (hasUnderline && /^[A-Da-d][\.\)]/.test(finalPara)) {
        finalPara = '#' + finalPara;
      }
      paragraphs.push(finalPara);
    }
  }

  return paragraphs.join('\n');
}

function parseQuestionsFromText(text: string) {
  const normalized = text.replace(/\r\n/g, '\n');
  const rawBlocks = normalized
    .split(/\n(?=Câu\s+\d+\s*[\.:])/g)
    .map(b => b.trim())
    .filter(b => b.startsWith("Câu"));

  const parsed: any[] = [];
  const failed: string[] = [];

  rawBlocks.forEach(block => {
    const lines = block
      .split('\n')
      .map(l => l.trim())
      .filter(l => l.length > 0);

    if (!/^Câu\s+\d+/i.test(lines[0])) {
      failed.push(block);
      return;
    }

    const questionLines: string[] = [];
    const optionLines: string[] = [];
    let sawOption = false;
    let currentOptionIdx = -1;

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      if (/^L(?:ời|oi)\s*gi(?:ải|ai)/i.test(line) || /^[*\s]*(?:Đ|D)áp\s*(?:án|an)[:\s]*/i.test(line)) {
        break;
      }
      if (optionRegex.test(line)) {
        sawOption = true;
        optionLines.push(line);
        currentOptionIdx++;
      } else {
        if (!sawOption) {
          questionLines.push(line);
        } else {
          if (currentOptionIdx >= 0) {
            optionLines[currentOptionIdx] += '<br/>' + line;
          }
        }
      }
    }

    if (optionLines.length < 2) {
      failed.push(block);
      return;
    }

    const questionText = questionLines.join('<br/>');
    const tmpOptions: string[] = [];
    const correctRawIndices: number[] = [];

    optionLines.forEach(line => {
      const m = line.match(optionRegex);
      if (!m) return;
      const hasHash = !!m[1];
      const letter = m[2].toUpperCase();
      const content = m[3].trim();
      const idx = letter.charCodeAt(0) - 'A'.charCodeAt(0);
      tmpOptions[idx] = content;
      if (hasHash) correctRawIndices.push(idx);
    });

    const finalOptions: string[] = [];
    let correctIndex: number | null = null;

    for (let rawIdx = 0; rawIdx < tmpOptions.length; rawIdx++) {
      if (typeof tmpOptions[rawIdx] === 'string') {
        const newIndex = finalOptions.length;
        if (correctRawIndices.includes(rawIdx) && correctIndex === null) {
          correctIndex = newIndex;
        }
        finalOptions.push(tmpOptions[rawIdx]);
      }
    }

    if (finalOptions.length < 2 || correctIndex === null) {
      failed.push(block);
      return;
    }

    parsed.push({
      question: questionText,
      options: finalOptions,
      correct: correctIndex
    });
  });

  return { parsed, failed };
}

const generateGameHtml = (questions: any[], config: any) => {
  const { eventName, team1Name, team2Name, timeLimit } = config;
  const questionsJson = JSON.stringify(questions).replace(/</g, '\\u003c');

  return `<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8">
  <title>Kéo Co Tri Thức</title>
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <script src="https://cdn.tailwindcss.com"></script>
  <script>
    window.MathJax = {
      tex: {inlineMath: [['$','$'], ['\\\\(','\\\\)']], processEscapes: true},
      svg: {fontCache: 'global'}
    };
  </script>
  <script src="https://cdn.jsdelivr.net/npm/mathjax@3/es5/tex-mml-chtml.js" async></script>
  <style>
    @import url('https://fonts.googleapis.com/css2?family=Nunito:wght@400;700;900&display=swap');
    body { font-family: 'Nunito', sans-serif; background-color: #1a1a2e; color: white; overflow: hidden; user-select: none; }
    .panel-blue { background-color: #2b4c7e; border: 4px solid #1e3a8a; border-radius: 20px; }
    .panel-red { background-color: #9b2c2c; border: 4px solid #7f1d1d; border-radius: 20px; }
    .center-bg { background-color: #f8f9fa; border-radius: 20px; position: relative; overflow: hidden; border: 4px solid #e9ecef; }
    .dashed-line { position: absolute; left: 50%; top: 0; bottom: 0; width: 6px; background-image: linear-gradient(to bottom, #2ed573 50%, transparent 50%); background-size: 100% 30px; transform: translateX(-50%); }
    .rope-wrapper { position: absolute; top: 50%; left: 50%; width: 1000px; height: 200px; transform: translate(-50%, -50%); transition: margin-left 0.3s ease-out; display: flex; align-items: center; justify-content: center; }
    
    .option-btn { background-color: #f8f9fa; color: #1f2937; border-radius: 12px; padding: 12px 16px; font-size: 18px; font-weight: bold; position: relative; cursor: pointer; transition: transform 0.1s, box-shadow 0.1s; display: flex; align-items: center; justify-content: center; text-align: center; box-shadow: 0 4px 6px rgba(0,0,0,0.1); border: 4px solid transparent; word-break: break-word; }
    .option-btn:active { transform: translateY(4px); box-shadow: 0 0px 0px rgba(0,0,0,0.1); }
    .key-hint { position: absolute; top: 8px; left: 8px; background-color: #9ca3af; color: white; font-size: 12px; font-weight: 900; width: 20px; height: 20px; display: flex; align-items: center; justify-content: center; border-radius: 6px; }
    
    .correct-anim { border-color: #10b981; background-color: #d1fae5; }
    .wrong-anim { border-color: #ef4444; background-color: #fee2e2; }
    
    .score-pill { background-color: #fbbf24; color: #92400e; font-weight: 900; padding: 4px 16px; border-radius: 999px; font-size: 24px; }
    
    mjx-container { max-width: 100%; overflow: hidden; vertical-align: middle; display: inline-block !important; }
    mjx-container > svg { display: inline !important; max-width: 100%; height: auto; }
    .question-content { width: 100%; word-break: break-word; text-align: left; }
  </style>
</head>
<body class="h-screen flex flex-col p-4 gap-4">
  <!-- Header -->
  <div class="flex justify-between items-center shrink-0 h-20 gap-4">
    <div class="text-4xl font-black text-yellow-400 uppercase tracking-wider flex-1 truncate" title="${eventName}">${eventName}</div>
    
    <div class="flex items-center gap-4 shrink-0">
      <div class="flex items-center gap-3 bg-gray-900/50 border border-gray-600 px-6 py-2 rounded-full max-w-[250px]">
        <div class="w-4 h-4 rounded-full bg-blue-400 shrink-0"></div>
        <span class="text-xl font-bold text-white truncate">${team1Name}</span>
        <span class="score-pill ml-2 shrink-0" id="t1-score">0</span>
      </div>
      
      <div class="flex flex-col items-center bg-black border-2 border-gray-700 rounded-full px-8 py-2 relative shrink-0">
        <div class="absolute -top-4 bg-pink-500 rounded-full p-1 border-2 border-white">
          <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="white" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/></svg>
        </div>
        <div class="text-4xl font-black text-white mt-1" id="timer">00:00</div>
      </div>

      <div class="flex items-center gap-3 bg-gray-900/50 border border-gray-600 px-6 py-2 rounded-full max-w-[250px]">
        <span class="score-pill mr-2 shrink-0" id="t2-score">0</span>
        <span class="text-xl font-bold text-white truncate">${team2Name}</span>
        <div class="w-4 h-4 rounded-full bg-red-500 shrink-0"></div>
      </div>
    </div>
    
    <div class="flex-1 flex justify-end gap-2">
      <button onclick="toggleFullscreen()" class="bg-gray-800 hover:bg-gray-700 p-3 rounded-lg flex flex-col items-center justify-center text-xs text-gray-300 border border-gray-600 shrink-0">
        <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="mb-1"><path d="M8 3H5a2 2 0 0 0-2 2v3"/><path d="M21 8V5a2 2 0 0 0-2-2h-3"/><path d="M3 16v3a2 2 0 0 0 2 2h3"/><path d="M16 21h3a2 2 0 0 0 2-2v-3"/></svg>
        Toàn Màn Hình
      </button>
    </div>
  </div>

  <!-- Main Game Area -->
  <div class="flex-1 flex gap-4 overflow-hidden">
    <!-- Team 1 Panel -->
    <div class="w-[30%] panel-blue p-6 flex flex-col shadow-2xl">
      <div class="flex-1 overflow-y-auto flex items-center justify-center text-xl font-bold leading-relaxed px-2" id="q-text-1">
        <div class="question-content">Đang tải...</div>
      </div>
      <div class="grid grid-cols-2 gap-4 mt-6 shrink-0" id="options-1"></div>
    </div>

    <!-- Center Tug of War -->
    <div class="flex-1 center-bg shadow-inner">
      <div class="dashed-line"></div>
      <div class="rope-wrapper" id="rope-wrapper">
        <div style="width: 100%; height: 6px; background: #8B4513; position: absolute; top: 50%; transform: translateY(-50%); z-index: 1;"></div>
        <div style="width: 20px; height: 40px; background: red; position: absolute; left: 50%; top: 50%; transform: translate(-50%, -50%); z-index: 2;"></div>
        <div style="position: absolute; left: 25%; top: 50%; transform: translateY(-50%); font-size: 80px; z-index: 3;">🏃‍♂️🏃‍♂️</div>
        <div style="position: absolute; right: 25%; top: 50%; transform: translateY(-50%) scaleX(-1); font-size: 80px; z-index: 3;">🏃‍♂️🏃‍♂️</div>
      </div>
    </div>

    <!-- Team 2 Panel -->
    <div class="w-[30%] panel-red p-6 flex flex-col shadow-2xl">
      <div class="flex-1 overflow-y-auto flex items-center justify-center text-xl font-bold leading-relaxed px-2" id="q-text-2">
        <div class="question-content">Đang tải...</div>
      </div>
      <div class="grid grid-cols-2 gap-4 mt-6 shrink-0" id="options-2"></div>
    </div>
  </div>

  <!-- Overlay -->
  <div id="overlay" class="fixed inset-0 bg-black/95 z-50 flex flex-col items-center justify-center hidden backdrop-blur-sm">
    <h1 id="winner-text" class="text-8xl font-black mb-6 text-center uppercase tracking-widest drop-shadow-2xl"></h1>
    <div class="text-4xl mb-12 text-yellow-400 font-bold" id="final-score"></div>
    <button onclick="startGame()" class="px-10 py-5 bg-gradient-to-r from-green-400 to-green-600 hover:from-green-500 hover:to-green-700 text-white rounded-2xl text-3xl font-black transition-transform active:scale-95 shadow-xl border-4 border-green-300">
      CHƠI LẠI
    </button>
  </div>

  <script>
    const QUESTIONS = ${questionsJson};
    const TIME_LIMIT = ${timeLimit};
    
    const T1_KEYS = ['Q', 'W', 'E', 'R'];
    const T2_KEYS_MAPPED = ['U', 'I', 'O', 'P'];

    let currentQIndex = 0;
    let t1Score = 0;
    let t2Score = 0;
    let ropePos = 0; // -5 to 5. Negative means T1 winning.
    let timeLeft = TIME_LIMIT;
    let timerInterval;
    let isAnswering = false;

    const ropeWrapper = document.getElementById('rope-wrapper');
    const timerEl = document.getElementById('timer');
    const overlay = document.getElementById('overlay');

    function formatTime(sec) {
      const m = Math.floor(sec / 60).toString().padStart(2, '0');
      const s = (sec % 60).toString().padStart(2, '0');
      return \`\${m}:\${s}\`;
    }

    function updateRope() {
      const maxSteps = 5;
      const stepSize = 60; // pixels per step
      let pos = ropePos;
      if (pos < -maxSteps) pos = -maxSteps;
      if (pos > maxSteps) pos = maxSteps;
      ropeWrapper.style.marginLeft = (pos * stepSize) + 'px';
    }

    function renderQuestion() {
      if (currentQIndex >= QUESTIONS.length) {
        endGame();
        return;
      }
      
      isAnswering = false;
      const q = QUESTIONS[currentQIndex];
      
      document.getElementById('q-text-1').innerHTML = \`<div class="question-content">\${q.question}</div>\`;
      document.getElementById('q-text-2').innerHTML = \`<div class="question-content">\${q.question}</div>\`;

      const opts1 = document.getElementById('options-1');
      const opts2 = document.getElementById('options-2');
      opts1.innerHTML = '';
      opts2.innerHTML = '';

      const t2KeysToUse = q.options.length === 2 ? ['O', 'P'] : ['U', 'I', 'O', 'P'];

      q.options.forEach((opt, idx) => {
        // Team 1 option
        const btn1 = document.createElement('button');
        btn1.className = 'option-btn';
        btn1.innerHTML = \`<span class="key-hint">\${T1_KEYS[idx] || (idx+1)}</span><span class="math-content">\${opt}</span>\`;
        btn1.onclick = () => handleAnswer(1, idx, btn1);
        opts1.appendChild(btn1);

        // Team 2 option
        const btn2 = document.createElement('button');
        btn2.className = 'option-btn';
        btn2.innerHTML = \`<span class="key-hint">\${t2KeysToUse[idx] || (idx+1)}</span><span class="math-content">\${opt}</span>\`;
        btn2.onclick = () => handleAnswer(2, idx, btn2);
        opts2.appendChild(btn2);
      });

      if (window.MathJax) {
        MathJax.typesetPromise();
      }
    }

    function handleAnswer(team, selectedIdx, btnEl) {
      if (isAnswering) return;
      isAnswering = true;

      const q = QUESTIONS[currentQIndex];
      const isCorrect = selectedIdx === q.correct;

      if (isCorrect) {
        btnEl.classList.add('correct-anim');
        if (team === 1) {
          t1Score++;
          ropePos -= 1;
          document.getElementById('t1-score').innerText = t1Score;
        } else {
          t2Score++;
          ropePos += 1;
          document.getElementById('t2-score').innerText = t2Score;
        }
      } else {
        btnEl.classList.add('wrong-anim');
        if (team === 1) {
          ropePos += 1;
        } else {
          ropePos -= 1;
        }
      }

      updateRope();

      if (ropePos <= -5) {
        setTimeout(() => endGame(1), 500);
        return;
      } else if (ropePos >= 5) {
        setTimeout(() => endGame(2), 500);
        return;
      }

      setTimeout(() => {
        currentQIndex++;
        renderQuestion();
      }, 1500);
    }

    function startGame() {
      currentQIndex = 0;
      t1Score = 0;
      t2Score = 0;
      ropePos = 0;
      timeLeft = TIME_LIMIT;
      
      document.getElementById('t1-score').innerText = '0';
      document.getElementById('t2-score').innerText = '0';
      updateRope();
      overlay.classList.add('hidden');
      
      renderQuestion();
      
      clearInterval(timerInterval);
      timerEl.innerText = formatTime(timeLeft);
      timerInterval = setInterval(() => {
        timeLeft--;
        timerEl.innerText = formatTime(timeLeft);
        if (timeLeft <= 0) {
          clearInterval(timerInterval);
          endGame();
        }
      }, 1000);
    }

    function endGame(instantWinner = null) {
      clearInterval(timerInterval);
      overlay.classList.remove('hidden');
      
      const winnerText = document.getElementById('winner-text');
      const finalScore = document.getElementById('final-score');
      
      let winner = 0;
      if (instantWinner) {
        winner = instantWinner;
      } else {
        if (ropePos < 0) winner = 1;
        else if (ropePos > 0) winner = 2;
        else {
          if (t1Score > t2Score) winner = 1;
          else if (t2Score > t1Score) winner = 2;
        }
      }

      if (winner === 1) {
        winnerText.innerText = '${team1Name} CHIẾN THẮNG!';
        winnerText.className = 'text-8xl font-black mb-6 text-center uppercase tracking-widest drop-shadow-2xl text-blue-400';
      } else if (winner === 2) {
        winnerText.innerText = '${team2Name} CHIẾN THẮNG!';
        winnerText.className = 'text-8xl font-black mb-6 text-center uppercase tracking-widest drop-shadow-2xl text-red-500';
      } else {
        winnerText.innerText = 'HÒA NHAU!';
        winnerText.className = 'text-8xl font-black mb-6 text-center uppercase tracking-widest drop-shadow-2xl text-gray-300';
      }

      finalScore.innerText = \`Tỉ số: \${t1Score} - \${t2Score}\`;
    }

    window.addEventListener('keydown', (e) => {
      if (isAnswering || overlay.classList.contains('hidden') === false) return;
      
      const key = e.key.toUpperCase();
      const q = QUESTIONS[currentQIndex];
      const t2KeysToUse = q.options.length === 2 ? ['O', 'P'] : ['U', 'I', 'O', 'P'];
      
      const t1Idx = T1_KEYS.indexOf(key);
      if (t1Idx !== -1 && t1Idx < q.options.length) {
        const btn = document.getElementById('options-1').children[t1Idx];
        if (btn) btn.click();
      }

      const t2Idx = t2KeysToUse.indexOf(key);
      if (t2Idx !== -1 && t2Idx < q.options.length) {
        const btn = document.getElementById('options-2').children[t2Idx];
        if (btn) btn.click();
      }
    });

    function toggleFullscreen() {
      if (!document.fullscreenElement) {
        document.documentElement.requestFullscreen().catch(err => {
          console.log(\`Error attempting to enable fullscreen: \${err.message}\`);
        });
      } else {
        document.exitFullscreen();
      }
    }

    startGame();
  </script>
</body>
</html>`;
};

export default function App() {
  const [inputText, setInputText] = useState('');
  const [generatedHtml, setGeneratedHtml] = useState('');
  const [status, setStatus] = useState('Chưa tạo game');
  const [questionCount, setQuestionCount] = useState(0);
  const [failedQuestions, setFailedQuestions] = useState<string[]>([]);
  
  const [config, setConfig] = useState({
    eventName: 'HỘI KHỎE PHÙ ĐỔNG BẢO QUANG',
    team1Name: 'Đội cá viên chiên',
    team2Name: 'Đội gà rán',
    timeLimit: 180,
    fileName: 'keo_co_tri_thuc.html'
  });

  const iframeRef = useRef<HTMLIFrameElement>(null);

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setStatus("Đang đọc file Word...");
    try {
      const text = await parseWordToHtmlString(file);
      setInputText(text);
      setStatus("Đã nạp văn bản từ Word, hãy bấm 'Tạo Game'.");
    } catch (err: any) {
      console.error(err);
      alert("Lỗi khi đọc file Word: " + err.message);
      setStatus("Lỗi khi đọc file Word.");
    }
  };

  const handleGenerate = () => {
    if (!inputText.trim()) {
      alert("Vui lòng dán nội dung hoặc tải file Word trước.");
      return;
    }

    const { parsed: questions, failed } = parseQuestionsFromText(inputText);
    setFailedQuestions(failed);

    if (!questions.length) {
      alert("Không tìm được câu hỏi hợp lệ. Kiểm tra lại format Câu 1., A./B./C./D. và dấu # cho đáp án đúng.");
      return;
    }

    const html = generateGameHtml(questions, config);
    setGeneratedHtml(html);
    setStatus("Đã tạo HTML game thành công.");
    setQuestionCount(questions.length);

    if (iframeRef.current) {
      iframeRef.current.srcdoc = html;
    }
  };

  const clearInput = () => {
    setInputText('');
    setGeneratedHtml('');
    setStatus('Chưa tạo game');
    setQuestionCount(0);
    setFailedQuestions([]);
    if (iframeRef.current) iframeRef.current.srcdoc = '';
  };

  const copyHtml = () => {
    if (!generatedHtml) {
      alert("Chưa có HTML để copy.");
      return;
    }
    navigator.clipboard.writeText(generatedHtml);
    alert("Đã copy HTML vào clipboard.");
  };

  const downloadHtml = () => {
    if (!generatedHtml) {
      alert("Chưa có HTML để tải.");
      return;
    }

    let fileName = config.fileName.trim() || "keo_co_tri_thuc.html";
    if (!fileName.toLowerCase().endsWith(".html")) fileName += ".html";

    const blob = new Blob([generatedHtml], { type: "text/html;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  };

  const openInNewTab = () => {
    if (!generatedHtml) {
      alert("Chưa có HTML để mở.");
      return;
    }
    const blob = new Blob([generatedHtml], { type: "text/html;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    window.open(url, '_blank');
  };

  return (
    <div className="min-h-screen bg-gray-50 text-gray-800 font-sans p-6">
      <div className="max-w-7xl mx-auto">
        
        <div className="text-center mb-10">
          <h1 className="text-4xl font-black text-teal-900 mb-3 flex items-center justify-center gap-3">
            <Swords size={40} className="text-teal-600" />
            Kéo Co Tri Thức Builder
          </h1>
          <p className="text-gray-600 text-lg">Dán nội dung hoặc tải Word → Tạo file HTML game Kéo Co để tải về và dùng offline.</p>
        </div>

        <div className="grid grid-cols-1 lg:grid-cols-12 gap-8">
          
          {/* LEFT: INPUT */}
          <div className="lg:col-span-5 space-y-6">
            <div className="bg-white rounded-2xl p-6 shadow-sm border border-gray-200">
              <h2 className="text-xl font-bold text-gray-800 mb-4 flex items-center gap-2">
                <Settings size={20} className="text-teal-500" />
                Cài đặt Game
              </h2>
              
              <div className="space-y-4">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Tên Sự Kiện</label>
                  <input 
                    type="text" 
                    value={config.eventName}
                    onChange={e => setConfig({...config, eventName: e.target.value})}
                    className="w-full px-4 py-2 rounded-xl border border-gray-300 focus:ring-2 focus:ring-teal-500 focus:border-teal-500 outline-none transition-all"
                  />
                </div>
                
                <div className="grid grid-cols-2 gap-4">
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">Tên Đội 1 (Xanh)</label>
                    <input 
                      type="text" 
                      value={config.team1Name}
                      onChange={e => setConfig({...config, team1Name: e.target.value})}
                      className="w-full px-4 py-2 rounded-xl border border-gray-300 focus:ring-2 focus:ring-teal-500 focus:border-teal-500 outline-none transition-all"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">Tên Đội 2 (Đỏ)</label>
                    <input 
                      type="text" 
                      value={config.team2Name}
                      onChange={e => setConfig({...config, team2Name: e.target.value})}
                      className="w-full px-4 py-2 rounded-xl border border-gray-300 focus:ring-2 focus:ring-teal-500 focus:border-teal-500 outline-none transition-all"
                    />
                  </div>
                </div>

                <div className="grid grid-cols-2 gap-4">
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">Thời gian (giây)</label>
                    <input 
                      type="number" 
                      value={config.timeLimit}
                      onChange={e => setConfig({...config, timeLimit: parseInt(e.target.value) || 60})}
                      className="w-full px-4 py-2 rounded-xl border border-gray-300 focus:ring-2 focus:ring-teal-500 focus:border-teal-500 outline-none transition-all"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">Tên file xuất ra</label>
                    <input 
                      type="text" 
                      value={config.fileName}
                      onChange={e => setConfig({...config, fileName: e.target.value})}
                      className="w-full px-4 py-2 rounded-xl border border-gray-300 focus:ring-2 focus:ring-teal-500 focus:border-teal-500 outline-none transition-all"
                    />
                  </div>
                </div>
              </div>
            </div>

            <div className="bg-white rounded-2xl p-6 shadow-sm border border-gray-200">
              <h2 className="text-xl font-bold text-gray-800 mb-4 flex items-center gap-2">
                <Upload size={20} className="text-teal-500" />
                Nhập Câu Hỏi
              </h2>
              
              <textarea 
                value={inputText}
                onChange={e => setInputText(e.target.value)}
                className="w-full h-64 p-4 rounded-xl border border-gray-300 focus:ring-2 focus:ring-teal-500 focus:border-teal-500 outline-none transition-all font-mono text-sm resize-y"
                placeholder="Câu 1. Số đối của 9,32 là:
A. 9,32
#B. -9,32

Câu 2. ...
#A. ...
B. ..."
              ></textarea>

              <div className="mt-4 p-4 bg-teal-50 rounded-xl text-sm text-teal-800">
                <strong>Quy ước format:</strong><br/>
                - Câu hỏi bắt đầu bằng: <code>Câu 1.</code>, <code>Câu 2.</code><br/>
                - Phương án: <code>A.</code>, <code>B.</code>, <code>C.</code>, <code>D.</code><br/>
                - Đáp án đúng có dấu <code>#</code> ở trước (VD: <code>#B. -9,32</code>)
              </div>

              <div className="mt-6">
                <label className="block text-sm font-medium text-gray-700 mb-2">Hoặc tải file Word (.docx)</label>
                <input 
                  type="file" 
                  accept=".docx" 
                  onChange={handleFileUpload}
                  className="block w-full text-sm text-gray-500 file:mr-4 file:py-2 file:px-4 file:rounded-full file:border-0 file:text-sm file:font-semibold file:bg-teal-50 file:text-teal-700 hover:file:bg-teal-100 transition-all cursor-pointer"
                />
              </div>

              <div className="mt-6 flex flex-wrap gap-3">
                <button 
                  onClick={handleGenerate}
                  className="flex-1 bg-teal-600 hover:bg-teal-700 text-white px-6 py-3 rounded-xl font-bold flex items-center justify-center gap-2 transition-all active:scale-95"
                >
                  <Play size={20} /> Tạo Game
                </button>
                <button 
                  onClick={clearInput}
                  className="bg-gray-200 hover:bg-gray-300 text-gray-700 px-6 py-3 rounded-xl font-bold flex items-center justify-center gap-2 transition-all active:scale-95"
                >
                  <Trash2 size={20} /> Xóa
                </button>
              </div>

              <div className="mt-4 flex items-center justify-between text-sm">
                <span className="bg-gray-100 px-3 py-1 rounded-full text-gray-600 font-medium">{status}</span>
                {questionCount > 0 && <span className="font-bold text-green-600">{questionCount} câu hỏi hợp lệ</span>}
              </div>

              {failedQuestions.length > 0 && (
                <div className="mt-4 p-4 bg-red-50 border border-red-200 rounded-xl text-sm text-red-800 max-h-64 overflow-y-auto">
                  <strong className="block mb-2 text-red-900">⚠️ Có {failedQuestions.length} câu hỏi cần xem lại (thiếu đáp án đúng hoặc sai format):</strong>
                  <ul className="space-y-2">
                    {failedQuestions.map((q, idx) => {
                      const firstLine = q.split('\n')[0].replace(/<br\/>/g, ' ').replace(/<img[^>]*>/g, '[Hình ảnh]');
                      return (
                        <li key={idx} className="bg-white p-2 rounded border border-red-100">
                          <strong>{firstLine}</strong>
                          <details className="mt-1 cursor-pointer">
                            <summary className="text-xs text-red-600 hover:text-red-800">Xem chi tiết</summary>
                            <pre className="mt-2 text-xs whitespace-pre-wrap text-gray-700 bg-gray-50 p-2 rounded font-mono break-words" dangerouslySetInnerHTML={{ __html: q }}></pre>
                          </details>
                        </li>
                      );
                    })}
                  </ul>
                </div>
              )}
            </div>
          </div>

          {/* RIGHT: PREVIEW */}
          <div className="lg:col-span-7 space-y-6">
            <div className="bg-white rounded-2xl p-6 shadow-sm border border-gray-200 h-full flex flex-col">
              <div className="flex items-center justify-between mb-4">
                <h2 className="text-xl font-bold text-gray-800 flex items-center gap-2">
                  <Play size={20} className="text-teal-500" />
                  Xem Trước Game
                </h2>
                <div className="flex gap-2">
                  <button 
                    onClick={copyHtml}
                    className="bg-gray-100 hover:bg-gray-200 text-gray-700 px-4 py-2 rounded-lg font-semibold flex items-center gap-2 transition-all text-sm"
                  >
                    <Copy size={16} /> Copy HTML
                  </button>
                  <button 
                    onClick={openInNewTab}
                    className="bg-blue-500 hover:bg-blue-600 text-white px-4 py-2 rounded-lg font-semibold flex items-center gap-2 transition-all text-sm"
                  >
                    <ExternalLink size={16} /> Mở Tab Mới
                  </button>
                  <button 
                    onClick={downloadHtml}
                    className="bg-green-500 hover:bg-green-600 text-white px-4 py-2 rounded-lg font-semibold flex items-center gap-2 transition-all text-sm"
                  >
                    <Download size={16} /> Tải HTML
                  </button>
                </div>
              </div>

              <div className="flex-1 bg-gray-900 rounded-xl overflow-hidden border-4 border-gray-800 relative min-h-[500px]">
                {!generatedHtml && (
                  <div className="absolute inset-0 flex items-center justify-center text-gray-500">
                    Bấm "Tạo Game" để xem trước
                  </div>
                )}
                <iframe 
                  ref={iframeRef}
                  className="w-full h-full bg-white"
                  title="Game Preview"
                ></iframe>
              </div>
            </div>
          </div>

        </div>
      </div>
    </div>
  );
}
