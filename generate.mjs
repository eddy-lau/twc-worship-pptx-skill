import fs from 'fs'
import https from 'https'
import http from 'http'
import PPTX from 'pptxgenjs'

function readJSON(filePath) {
  const raw = fs.readFileSync(filePath, 'utf8')
  return JSON.parse(raw)
}

// ─── Templates (exact parity with Template.ts) ───────────────────────────────

const TEMPLATES = {
  top4: {
    name: '四行文字在上方',
    maxLinesPerSlide: 4,
    coverTitleY: '5%',
    masterTextY: '0%',
    lyricsBackgroundTransparency: 100,
    songNameCoords:  { x: '20%', y: '0%',  w: '60%', h: '15%' },
    copyrightCoords: { x: '20%', y: '15%', w: '60%', h: '20%' },
    lyricsCoords:    { x: '15%', y: '0%',  w: '70%', h: '50%' },
    markerCoords:    { x: '15%', y: '0%',  w: '70%', h: '10%' },
    lyricsMaxLineLength: 14,
  },
  top2: {
    name: '兩行文字在上方',
    maxLinesPerSlide: 2,
    maxLinesPerSlideHard: 3,
    coverTitleY: '5%',
    masterTextY: '0%',
    lyricsBackgroundTransparency: 100,
    songNameCoords:  { x: '20%', y: '0%',  w: '60%', h: '15%' },
    copyrightCoords: { x: '20%', y: '15%', w: '60%', h: '20%' },
    lyricsCoords:    { x: '15%', y: '0%',  w: '70%', h: '28%' },
    markerCoords:    { x: '15%', y: '0%',  w: '70%', h: '10%' },
    lyricsMaxLineLength: 14,
  },
  bottom2: {
    name: '兩行文字在下方',
    maxLinesPerSlide: 2,
    coverTitleY: '75%',
    masterTextY: '66%',
    lyricsBackgroundTransparency: 0,
    songNameCoords:  { x: '20%', y: '0%',  w: '60%', h: '15%' },
    copyrightCoords: { x: '20%', y: '15%', w: '60%', h: '20%' },
    lyricsCoords:    { x: '0%',  y: '67%', w: '100%', h: '28%' },
    markerCoords:    null,
    lyricsMaxLineLength: 20,
  },
}

// ─── LyricsParser (exact parity with LyricsParser.ts) ────────────────────────

const MARKERS = { b: 'Bridge', B: 'Bridge', c: '副歌', C: '副歌' }
const PAGE_BREAK = '--page-break--'

function preprocessLines(lyrics) {
  return lyrics.split('\n')
    .map(l => l.trim())
    .map(l => l.length === 0 ? PAGE_BREAK : l)
    .filter(l => l.length > 0)
}

function shouldStartNewSlide(line, lineCount, template) {
  const hard = template.maxLinesPerSlideHard || template.maxLinesPerSlide
  if (lineCount >= hard) return true
  if (lineCount >= template.maxLinesPerSlide && line.match(/^[\d副a-zA-Z]/)) return true
  return false
}

// Smart split: respects soft/hard limits and avoids orphan single lines.
// For top2 (soft=2, hard=3): prefer 2-line slides, but allow 3 if it avoids a 1-line orphan.
function splitParagraphIntoSlides(paraLines, template) {
  const soft = template.maxLinesPerSlide
  const hard = template.maxLinesPerSlideHard || soft
  const slides = []
  let i = 0
  while (i < paraLines.length) {
    const remaining = paraLines.length - i
    // Would a soft-limit split leave exactly 1 orphan? Use hard limit instead.
    if (remaining > soft && remaining <= hard + 1 && remaining - soft === 1 && hard >= soft + 1) {
      // e.g. 3 lines remaining, soft=2, hard=3 → take all 3
      slides.push(paraLines.slice(i, i + remaining))
      i += remaining
    } else {
      slides.push(paraLines.slice(i, i + soft))
      i += soft
    }
  }
  return slides
}

function createLyricsSlide(text, template) {
  let marker = ''
  let content = text

  if (text.match(/^[a-zA-Z]/) && template.markerCoords) {
    const char = text.charAt(0)
    if (MARKERS[char]) {
      marker = MARKERS[char]
      content = text.replace(/^[a-zA-Z]/, '')
    }
  }

  return { type: 'lyrics', text: content, marker }
}

function parseLyricsToSlides(lyrics, template) {
  const result = []
  result.push({ type: 'cover' })

  if (!lyrics) return result

  const lines = preprocessLines(lyrics)
  let lineCount = 0
  let text = ''

  for (const line of lines) {
    if (line === PAGE_BREAK) {
      if (text) result.push(createLyricsSlide(text, template))
      text = ''
      lineCount = 0
      continue
    }

    if (shouldStartNewSlide(line, lineCount, template)) {
      if (text) result.push(createLyricsSlide(text, template))
      text = ''
      lineCount = 0
    }

    text = lineCount === 0 ? line : text + '\n' + line
    lineCount++
  }

  if (text) result.push(createLyricsSlide(text, template))
  return result
}

// ─── PPTGenerator (exact parity with PPTGenerator.ts) ────────────────────────

const CCMA_LOGO = '/Volumes/Orico/OpenClaw/workspace/Projects/Personal/twc-worship-pptx/src/modules/pptx/images/ccma_twc_logo.png'
const TWC_LOGO  = '/Volumes/Orico/OpenClaw/workspace/Projects/Personal/twc-worship-pptx/src/modules/pptx/images/twc_logo.png'
const BACKGROUNDS_DIR = '/Volumes/Orico/OpenClaw/workspace/Projects/Personal/twc-worship-pptx/public/stock-backgrounds'

// Worship-themed backgrounds (skip animated GIFs and non-worship images)
const WORSHIP_BACKGROUNDS = [
  'Picture1.jpg',
  'Picture4.jpg',
  'Picture6.jpg',
  'Picture7.jpg',
  'Picture8.jpg',
  'Picture9.jpg',
  'Picture10.jpg',
  'Picture11.jpg',
  'worship2.jpg',
  '1.jpg',
  '2.jpg',
  '5.jpg',
  '6.jpg',
  'sunrise.jpg',
  'Heart to Heart.jpg',
  'The Grape Vine.jpg',
  'WallpaperSafari.jpg',
  'a.jpg',
].map(f => `${BACKGROUNDS_DIR}/${f}`)

// pptxgenjs mutates shadow/glow objects in-place (converts pts to EMU on the object itself).
// Always use factory functions so each addText call gets a fresh object.
const TEXT_SHADOW = () => ({ type: 'outer', color: '7F7F7F', opacity: 0.47, angle: 45, blur: 3, offset: 3 })
const TEXT_GLOW   = () => ({ size: 10, color: '000000', opacity: 1 })

function createMasterSlide(pres, title, template, backgroundImage) {
  const h = (1273 - 946) / (1273 - 291) * 100  // ~33.3%
  const y = template.masterTextY
  const transparency = template.lyricsBackgroundTransparency

  let backgroundObj
  if (backgroundImage) {
    if (backgroundImage.startsWith('data:')) {
      const [mime, base64] = backgroundImage.split(',')
      const mimeType = mime.split(':')[1].split(';')[0]
      const type = mimeType.split('/')[1] === 'jpeg' ? 'jpg' : mimeType.split('/')[1]
      backgroundObj = { data: base64, type }
    } else {
      backgroundObj = { path: backgroundImage }
    }
  } else {
    backgroundObj = { fill: '0000FF' }
  }

  // Match original PPTGenerator.ts exactly - logos first, then rect
  pres.defineSlideMaster({
    title,
    background: backgroundObj,
    objects: [
      { image: {
          path: CCMA_LOGO,
          x: '3%',
          y: '3%',
          w: 0.98,
          h: 0.98
        }
      },
      { image: {
          path: TWC_LOGO,
          x: '85%',
          y: '5%',
          w: (186/104)*0.7,
          h: 0.7
        }
      },
      { rect: {
          x: '0%',
          y: `${y}%`,
          w: '100%',
          h: `${h}%`,
          fill: { color: '6666FF', transparency }
        }
      },
    ],
  })
}

function addPresentationCover(pres, template) {
  const slide = pres.addSlide({ masterName: 'MASTER' })
  slide.addText('敬拜讚美', {
    x: '0%', y: template.coverTitleY, w: '100%', h: '20%',
    align: 'center',
    shrinkText: true,
    bold: true,
    color: 'FFC000',
    fontFace: 'Microsoft JhengHei',
    fontSize: 68,
    glow: TEXT_GLOW(),
    shadow: TEXT_SHADOW(),
    lang: 'zh-HK',
  })
}

function addSongCover(pres, name, copyright, template, backgroundPath) {
  const slide = pres.addSlide({ masterName: 'MASTER' })

  // Apply background if provided
  if (backgroundPath) {
    if (backgroundPath.startsWith('data:')) {
      // data URI
      const [mime, base64] = backgroundPath.split(',')
      const mimeType = mime.split(':')[1].split(';')[0]
      const type = mimeType.split('/')[1] === 'jpeg' ? 'jpg' : mimeType.split('/')[1]
      slide.background = { data: base64, type }
    } else {
      slide.background = { path: backgroundPath }
    }
  }

  slide.addText(`【${name}】`, {
    ...template.songNameCoords,
    align: 'center',
    shrinkText: true,
    bold: true,
    color: 'FFFFFF',
    fontFace: 'Microsoft JhengHei',
    fontSize: 36,
    glow: TEXT_GLOW(),
    shadow: TEXT_SHADOW(),
    lang: 'zh-HK',
  })

  if (copyright) {
    slide.addText(copyright, {
      ...template.copyrightCoords,
      align: 'center',
      shrinkText: true,
      bold: true,
      color: 'FFFFFF',
      fontFace: 'Microsoft JhengHei',
      fontSize: 24,
      glow: TEXT_GLOW(),
      shadow: TEXT_SHADOW(),
      lang: 'zh-HK',
    })
  }
}

function addLyricsSlide(pres, text, marker, template, backgroundPath) {
  const slide = pres.addSlide({ masterName: 'MASTER' })

  // Apply background if provided
  if (backgroundPath) {
    if (backgroundPath.startsWith('data:')) {
      const [mime, base64] = backgroundPath.split(',')
      const mimeType = mime.split(':')[1].split(';')[0]
      const type = mimeType.split('/')[1] === 'jpeg' ? 'jpg' : mimeType.split('/')[1]
      slide.background = { data: base64, type }
    } else {
      slide.background = { path: backgroundPath }
    }
  }

  let markerHeight = 0
  if (marker && template.markerCoords) {
    slide.addText(marker, {
      ...template.markerCoords,
      align: 'center',
      shrinkText: true,
      bold: true,
      color: 'FFFFFF',
      fontFace: 'Microsoft JhengHei',
      fontSize: 22,
      glow: TEXT_GLOW(),
      shadow: TEXT_SHADOW(),
      lang: 'zh-HK',
    })
    markerHeight = parseFloat(`${template.markerCoords.h}`)
  }

  const baseY = parseFloat(`${template.lyricsCoords.y}`)
  const finalY = `${markerHeight + baseY}%`

  slide.addText(text, {
    ...template.lyricsCoords,
    y: finalY,
    align: 'center',
    shrinkText: true,
    bold: true,
    color: 'FFFFFF',
    fontFace: 'Microsoft JhengHei',
    fontSize: 36,
    glow: TEXT_GLOW(),
    shadow: TEXT_SHADOW(),
    lang: 'zh-HK',
  })
}

async function buildPpt(input, outPath) {
  const pres = new PPTX()
  pres.layout = 'LAYOUT_16x9'

  const template = TEMPLATES[input.template || 'top4'] || TEMPLATES.top4

  // Create default master (only one master named 'MASTER', no background)
  createMasterSlide(pres, 'MASTER', template)

  // Presentation cover
  addPresentationCover(pres, template)

  const songs = input.songs || []

  // AI conversion options: read from input.aiConversion
  // { enabled: true, apiKey: "sk-...", apiBase: "https://..." (optional) }
  const aiOptions = input.aiConversion || null

  for (let i = 0; i < songs.length; i++) {
    const song = songs[i]

    // Auto-assign background: use song.backgroundImage if provided,
    // otherwise cycle through worship backgrounds
    const bgPath = song.backgroundImage ||
      WORSHIP_BACKGROUNDS[i % WORSHIP_BACKGROUNDS.length]

    await addSong(pres, song, template, bgPath, aiOptions)
  }

  const buf = await pres.write('nodebuffer')
  fs.writeFileSync(outPath, buf)
}

// ─── Divine You conversion ──────────────────────────────────────────────────
// Convert "你" → "祢" when it refers to God in worship lyrics.
function convertDivineYou(text) {
  if (!text || typeof text !== 'string') return text

  const worshipIndicators = [
    '敬拜','讚美','主','神','耶穌','天父','基督','救主','恩典','救恩','榮耀'
  ]
  const strongPhrases = [
    '我愛你','感謝你','仰望你','跟隨你','信靠你','依靠你','敬拜你','讚美你','歌頌你'
  ]

  const lower = text

  // If the whole lyrics contain any worship indicators or strong phrases,
  // assume most instances of single-character "你" refer to God.
  const hasIndicator = worshipIndicators.some(w => lower.includes(w))
  const hasStrong = strongPhrases.some(p => lower.includes(p))

  // Heuristic: convert when indicators found, or when any strong phrase exists,
  // or by default (conservative: default to convert unless probable non-God contexts found)
  let shouldConvert = false
  if (hasIndicator || hasStrong) shouldConvert = true
  else {
    // Look for likely non-God contexts: greetings or conversational patterns
    const nonGodPatterns = ['你好','你們','你的','你是','你才','你會','你有']
    const nonGod = nonGodPatterns.some(p => lower.includes(p))
    // default assumption per requirement: in worship lyrics, convert when in doubt
    shouldConvert = !nonGod
  }

  if (!shouldConvert) return text

  // Replace single-character 你 not followed by 們 (so 你們 stays) with 祢
  // Use a replacement that preserves surrounding characters.
  return text.replace(/你(?!們)/g, '祢')
}

// ─── Resolve AI config from OpenClaw or input ───────────────────────────────
// Priority: input.aiConversion.apiKey > skill config > Ollama local fallback
function resolveAIConfig(inputAI) {
  // 1. Explicit values in input JSON take priority
  if (inputAI?.apiKey) {
    return {
      apiKey: inputAI.apiKey,
      apiBase: inputAI.apiBase || 'https://api.openai.com',
      model: inputAI.model || 'gpt-4o-mini',
    }
  }

  // 2. Read from OpenClaw config: ~/.openclaw/openclaw.json skills.entries['twc-worship-pptx']
  try {
    const configPath = `${process.env.HOME}/.openclaw/openclaw.json`
    const config = JSON.parse(fs.readFileSync(configPath, 'utf8'))

    // Check skill-specific config first
    const skillCfg = config.skills?.entries?.['twc-worship-pptx']
    if (skillCfg?.apiKey) {
      return {
        apiKey: skillCfg.apiKey,
        apiBase: skillCfg.apiBase || 'https://api.openai.com',
        model: skillCfg.model || 'gpt-4o-mini',
      }
    }

    // Try to use the agent's configured model provider
    const agentModel = config.agents?.list?.['0']?.model || ''  // e.g. "zai/glm-5"
    const [providerName] = agentModel.split('/')
    const provider = config.models?.providers?.[providerName]
    if (provider?.apiKey) {
      return {
        apiKey: provider.apiKey,
        apiBase: provider.baseUrl || 'https://api.openai.com',
        model: agentModel.split('/')[1] || 'gpt-4o-mini',
      }
    }
  } catch (_) {}

  // 3. Env vars
  const envKey = process.env.OPENAI_API_KEY || process.env.ZAI_API_KEY
  if (envKey) {
    return {
      apiKey: envKey,
      apiBase: process.env.OPENAI_BASE_URL || 'https://api.openai.com',
      model: process.env.AI_MODEL || 'gpt-4o-mini',
    }
  }

  // 4. Local Ollama fallback (no key needed)
  return {
    apiKey: 'ollama',
    apiBase: 'http://127.0.0.1:11434',
    model: 'qwen3:latest',
  }
}

// ─── AI-powered Divine You conversion (Option 2) ────────────────────────────
// Uses OpenAI-compatible API to convert 你→祢 with full context understanding.
// Falls back to rule-based convertDivineYou() on error.
async function convertDivineYouAI(text, apiKey, apiBase, model) {
  if (!text || typeof text !== 'string') return text

  const base = (apiBase || 'https://api.openai.com').replace(/\/$/, '')
  const url = new URL('/v1/chat/completions', base)
  const body = JSON.stringify({
    model: model || 'gpt-4o-mini',
    temperature: 0,
    think: false,
    messages: [
      {
        role: 'system',
        content: `你是繁體中文敬拜詩歌編輯。請判斷歌詞中的「你」字是否指向神（上帝、耶穌、天父），若是則替換為「祢」；若「你」是指向人（信徒、聽者、被神保護或祝福的人），則保留「你」不變。
判斷原則：
- 若歌詞是人向神說話、讚美神、感謝神、呼求神，此「你」指神 → 換成「祢」
- 若歌詞是神向人說話、神保護「你」、神祝福「你」，此「你」指人 → 保留「你」
- 「你們」一律保留不變
不要修改其他文字，不要添加解釋，只需返回修改後的歌詞原文。`,
      },
      {
        role: 'user',
        content: text,
      },
    ],
  })

  return new Promise((resolve) => {
    const transport = url.protocol === 'https:' ? https : http
    const req = transport.request(
      {
        hostname: url.hostname,
        port: url.port || 443,
        path: url.pathname,
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Authorization': `Bearer ${apiKey}`,
        },
      },
      (res) => {
        let data = ''
        res.on('data', (chunk) => { data += chunk })
        res.on('end', () => {
          try {
            const json = JSON.parse(data)
            const result = json.choices?.[0]?.message?.content?.trim()
            if (result) {
              resolve(result)
            } else {
              console.error('[AI conversion] Unexpected response, falling back:', data.slice(0, 200))
              resolve(convertDivineYou(text))
            }
          } catch (e) {
            console.error('[AI conversion] Parse error, falling back:', e.message)
            resolve(convertDivineYou(text))
          }
        })
      }
    )
    req.on('error', (e) => {
      console.error('[AI conversion] Request error, falling back:', e.message)
      resolve(convertDivineYou(text))
    })
    req.write(body)
    req.end()
  })
}

// ─── Section structure analysis ─────────────────────────────────────────────
// Map English section tags → Chinese display labels
const SECTION_LABELS = {
  verse:   '詩節',
  chorus:  '副歌',
  bridge:  '橋段',
  intro:   '前奏',
  outro:   '尾聲',
  prechorus: '前副歌',
  tag:     '尾段',
}

// Parse [section] markers embedded in lyrics text into per-paragraph metadata.
// Returns array of { section, lines[] }
function parseSectionedLyrics(lyrics) {
  const paragraphs = []
  let currentSection = null
  let currentLines = []

  for (const rawLine of lyrics.split('\n')) {
    const sectionMatch = rawLine.trim().match(/^\[(\w+)\]$/)
    if (sectionMatch) {
      if (currentLines.length > 0 || currentSection !== null) {
        paragraphs.push({ section: currentSection, lines: currentLines })
        currentLines = []
      }
      currentSection = sectionMatch[1].toLowerCase()
    } else {
      currentLines.push(rawLine)
    }
  }
  if (currentLines.length > 0 || currentSection !== null) {
    paragraphs.push({ section: currentSection, lines: currentLines })
  }
  return paragraphs
}

// Re-assemble paragraphs into plain lyrics (stripping section tags)
function paragraphsToLyrics(paragraphs) {
  return paragraphs.map(p => p.lines.join('\n')).join('\n\n')
}

// Search for song structure info to assist the LLM
async function fetchSongStructureHint(songName) {
  try {
    // Use a simple web fetch against kkbox / christianstudy for structure hints
    const query = encodeURIComponent(`${songName} 歌詞 verse chorus bridge 結構`)
    const url = `https://www.google.com/search?q=${query}&num=3`
    // We don't actually fetch google (bot-blocked), but pass songName context to LLM directly
    return null
  } catch (_) {
    return null
  }
}

// Ask LLM to annotate lyrics with [verse]/[chorus]/[bridge] markers.
// Returns annotated lyrics string.
async function analyzeStructureAI(songName, lyrics, cfg) {
  const base = (cfg.apiBase || 'https://api.openai.com').replace(/\/$/, '')
  const url = new URL('/v1/chat/completions', base)

  const body = JSON.stringify({
    model: cfg.model || 'qwen3:latest',
    temperature: 0,
    think: false,
    messages: [
      {
        role: 'system',
        content: `你是敬拜詩歌結構分析師。請分析歌詞的段落結構，在每個段落前插入對應的標記：
[verse] = 詩節（主歌）
[chorus] = 副歌（反覆唱的主要部分）
[bridge] = 橋段（過渡段，通常只出現一次）
[prechorus] = 前副歌
[tag] = 尾段

規則：
- 每個空行分隔的段落前加上一個標記
- 重複出現相同或相似內容的段落標為 [chorus]
- 只出現一次、歌詞不同的段落標為 [verse]
- 橋段通常情緒或節奏轉換，標為 [bridge]
- 直接在段落上方插入標記，不要修改歌詞本身
- 只輸出帶標記的歌詞，不要解釋`,
      },
      {
        role: 'user',
        content: `歌名：${songName}\n\n${lyrics}`,
      },
    ],
  })

  return new Promise((resolve) => {
    const transport = url.protocol === 'https:' ? https : http
    const req = transport.request(
      {
        hostname: url.hostname,
        port: url.port || 443,
        path: url.pathname,
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Authorization': `Bearer ${cfg.apiKey}`,
        },
      },
      (res) => {
        let data = ''
        res.on('data', chunk => { data += chunk })
        res.on('end', () => {
          try {
            const json = JSON.parse(data)
            const result = json.choices?.[0]?.message?.content?.trim()
            if (result && result.includes('[')) {
              resolve(result)
            } else {
              console.error('[Structure AI] Bad response, skipping structure:', data.slice(0, 200))
              resolve(lyrics)
            }
          } catch (e) {
            console.error('[Structure AI] Parse error, skipping structure:', e.message)
            resolve(lyrics)
          }
        })
      }
    )
    req.on('error', e => {
      console.error('[Structure AI] Request error, skipping structure:', e.message)
      resolve(lyrics)
    })
    req.write(body)
    req.end()
  })
}

async function addSong(pres, song, template, backgroundPath, aiOptions) {
  addSongCover(pres, song.name, song.copyright, template, backgroundPath)

  const lyrics = song.lyrics || ''
  let structuredLyrics = lyrics
  let convertedLyrics

  if (aiOptions?.enabled) {
    const cfg = resolveAIConfig(aiOptions)

    // Step 1: Analyze song structure (unless user already provided markers)
    const hasManualMarkers = /^\[(verse|chorus|bridge|prechorus|tag|intro|outro)\]/im.test(lyrics)
    if (!hasManualMarkers && aiOptions.structure !== false) {
      console.error(`[Structure AI] Analyzing structure for: ${song.name}`)
      structuredLyrics = await analyzeStructureAI(song.name, lyrics, cfg)
    }

    // Step 2: Extract plain lyrics for 你→祢 conversion
    const paragraphs = parseSectionedLyrics(structuredLyrics)
    const plainLyrics = paragraphsToLyrics(paragraphs)
    const convertedPlain = await convertDivineYouAI(plainLyrics, cfg.apiKey, cfg.apiBase, cfg.model)

    // Step 3: Re-inject section markers into converted lyrics
    const convertedParaTexts = convertedPlain.split(/\n\n+/)
    const reassembled = paragraphs.map((p, i) => {
      const sectionTag = p.section ? `[${p.section}]\n` : ''
      return sectionTag + (convertedParaTexts[i] ?? p.lines.join('\n'))
    }).join('\n\n')

    convertedLyrics = reassembled
  } else {
    convertedLyrics = convertDivineYou(lyrics)
  }

  // Parse sections and generate slides
  const paragraphs = parseSectionedLyrics(convertedLyrics)
  let verseCount = 0
  for (const para of paragraphs) {
    const paraText = para.lines.join('\n').trim()
    if (!paraText) continue

    let lyricsForSlides
    if (para.section === 'verse' || para.section === null) {
      // Verse: prepend verse number to first line (inline, no separate marker)
      verseCount++
      const paraLines = paraText.split('\n')
      paraLines[0] = `${verseCount} ${paraLines[0]}`
      lyricsForSlides = paraLines.join('\n')
    } else {
      // Chorus/bridge/etc: use section label as marker, no number
      lyricsForSlides = paraText
    }

    const sectionLabel = (para.section && para.section !== 'verse')
      ? (SECTION_LABELS[para.section] || para.section)
      : ''

    // Smart split into slide-sized chunks
    const paraLines = lyricsForSlides.split('\n')
    const chunks = splitParagraphIntoSlides(paraLines, template)
    let isFirstChunk = true
    for (const chunk of chunks) {
      if (chunk.length === 0) continue
      const slideText = chunk.join('\n')
      // Only first chunk of a section gets the label; subsequent are unlabelled
      addLyricsSlide(pres, slideText, isFirstChunk ? sectionLabel : '', template, backgroundPath)
      isFirstChunk = false
    }
  }
}

// Export for testing
export { convertDivineYou }

async function main() {
  const argv = process.argv.slice(2)
  if (argv.length < 1) {
    console.error('Usage: node generate.mjs input.json [output.pptx]')
    process.exit(2)
  }

  // Test mode
  if (argv[0] === '--run-tests') {
    // Simple tests
    const tests = [
      { in: '我愛你，主啊，感謝你。', out: '我愛祢，主啊，感謝祢。' },
      { in: '你好，弟兄。', out: '你好，弟兄。' },
      { in: '你們要讚美主', out: '你們要讚美主' },
      { in: '仰望你\n我信靠你', out: '仰望祢\n我信靠祢' },
    ]
    let ok = true
    for (const t of tests) {
      const r = convertDivineYou(t.in)
      const pass = r === t.out
      console.log(t.in, '=>', r, pass ? 'OK' : `FAIL (expected: ${t.out})`)
      if (!pass) ok = false
    }
    process.exit(ok ? 0 : 1)
  }

  const inputPath = argv[0]
  const outPath = argv[1] || 'worship.pptx'
  try {
    const input = readJSON(inputPath)
    await buildPpt(input, outPath)
    console.log(outPath)
  } catch (err) {
    console.error('Error:', err?.stack ?? err)
    process.exit(1)
  }
}

main()
