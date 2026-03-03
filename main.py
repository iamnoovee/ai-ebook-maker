from fastapi import FastAPI, UploadFile, File, Form
from fastapi.responses import HTMLResponse, FileResponse
from pydantic import BaseModel
import docx
from docx.shared import Mm, Pt, RGBColor
from docx.enum.text import WD_BREAK, WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
import json
import io
import os
import google.generativeai as genai

# 1. ใส่กุญแจเวทมนตร์ของคุณตรงนี้
genai.configure(api_key="AIzaSyBQJG1rFZZ0G6HUvdOKCC7Gnh0ZTo_u03A")
model = genai.GenerativeModel('gemini-2.5-flash')

app = FastAPI()

# --- โครงสร้างข้อมูล ---
class OutlineRequest(BaseModel):
    genre: str
    theme: str
    language: str
    chapter_count: int
    tone: str

class ChapterRequest(BaseModel):
    genre: str
    theme: str
    chapter_title: str
    user_vision: str
    language: str
    tone: str

class MarketingRequest(BaseModel):
    genre: str
    theme: str
    outline: list
    language: str

class CompileRequest(BaseModel):
    title: str
    author_name: str
    page_size: str
    theme_color: str
    chapters: list

# --- ฟังก์ชันช่วยเหลือ: เซ็ตฟอนต์และสี (ใช้ร่วมกันทั้ง 2 โหมด) ---
def set_style(style, font_name, theme_color_name, is_heading=False):
    style.font.name = font_name
    rFonts = style.element.get_or_add_rPr().get_or_add_rFonts()
    rFonts.set(qn('w:ascii'), font_name)     
    rFonts.set(qn('w:hAnsi'), font_name)     
    rFonts.set(qn('w:cs'), font_name) 
    
    if is_heading:
        if theme_color_name == "Classic":
            style.font.color.rgb = RGBColor(0x33, 0x33, 0x33) # Dark Gray
        elif theme_color_name == "Earth":
            style.font.color.rgb = RGBColor(0x65, 0x43, 0x21) # Dark Brown
        elif theme_color_name == "Elegant":
            style.font.color.rgb = RGBColor(0x00, 0x33, 0x66) # Navy Blue
        elif theme_color_name == "Pastel":
            style.font.color.rgb = RGBColor(0xDB, 0x70, 0x93) # Pale Violet Red

def apply_page_margins(section, page_size):
    if page_size == "A5":
        section.page_width = Mm(148); section.page_height = Mm(210)
        section.top_margin = Mm(15); section.bottom_margin = Mm(15)
        section.left_margin = Mm(15); section.right_margin = Mm(15)
    else:
        section.page_width = Mm(210); section.page_height = Mm(297)
        section.top_margin = Mm(20); section.bottom_margin = Mm(20)
        section.left_margin = Mm(20); section.right_margin = Mm(20)

# --- 1. หน้าเว็บหลัก (UI 2 โหมด) ---
@app.get("/", response_class=HTMLResponse)
def read_root():
    html_content = """
    <!DOCTYPE html>
    <html lang="th">
    <head>
        <meta charset="UTF-8">
        <title>AI Publisher Pro (2-in-1)</title>
        <style>
            body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f6f9; margin: 0; padding: 30px; color: #333; }
            .header { text-align: center; margin-bottom: 30px; }
            .header h1 { color: #2c3e50; font-size: 36px; margin-bottom: 5px; }
            .container { max-width: 900px; margin: 0 auto; background: white; padding: 40px; border-radius: 15px; box-shadow: 0 10px 30px rgba(0,0,0,0.05); }
            h2 { color: #8e44ad; border-bottom: 2px solid #f0f2f5; padding-bottom: 10px; margin-top: 40px; }
            .step-tag { display: inline-block; background: #8e44ad; color: white; padding: 5px 15px; border-radius: 20px; font-size: 14px; font-weight: bold; margin-bottom: 15px; }
            .form-row { display: flex; gap: 20px; margin-bottom: 20px; }
            .form-group { flex: 1; text-align: left; }
            label { font-weight: bold; display: block; margin-bottom: 8px; color: #34495e; font-size: 14px;}
            select, input[type="text"], input[type="number"], textarea { width: 100%; padding: 12px; border: 1px solid #bdc3c7; border-radius: 8px; font-size: 15px; font-family: inherit; box-sizing: border-box; }
            textarea { height: 100px; resize: vertical; }
            input[type="file"] { border: 2px dashed #bdc3c7; padding: 15px; border-radius: 10px; width: 100%; cursor: pointer; box-sizing: border-box; margin-bottom: 10px; }
            button { background-color: #8e44ad; color: white; border: none; padding: 15px 25px; font-size: 16px; border-radius: 8px; cursor: pointer; transition: 0.3s; font-weight: bold; width: 100%; margin-top: 10px; }
            button:hover { background-color: #9b59b6; }
            button:disabled { background-color: #bdc3c7; cursor: not-allowed; }
            .btn-success { background-color: #27ae60; }
            .btn-success:hover { background-color: #2ecc71; }
            .btn-warning { background-color: #f39c12; }
            .btn-warning:hover { background-color: #e67e22; }
            .btn-mode { padding: 20px; font-size: 18px; border-radius: 10px; background-color: #ecf0f1; color: #2c3e50; border: 2px solid transparent; width: 48%; display: inline-block; box-sizing: border-box; }
            .btn-mode:hover { background-color: #e0e6ed; }
            .btn-mode.active { background-color: #fdf2e9; border: 2px solid #e67e22; color: #d35400; }
            .chapter-card { border: 1px solid #e0e0e0; padding: 20px; border-radius: 10px; margin-bottom: 20px; background: #fafafa; }
            .chapter-card h3 { margin-top: 0; color: #2980b9; }
            .chapter-content { min-height: 200px; margin-top: 15px; display: none; line-height: 1.6; }
            .marketing-box { background: #fff8e1; border-left: 5px solid #f39c12; padding: 20px; margin: 20px 0; border-radius: 5px; white-space: pre-wrap; display: none; line-height: 1.6; }
            .loader { border: 4px solid #f3f3f3; border-top: 4px solid #fff; border-radius: 50%; width: 20px; height: 20px; animation: spin 1s linear infinite; display: inline-block; vertical-align: middle; margin-left: 10px; display: none; }
            @keyframes spin { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }
            #mode-formatter, #mode-ghostwriter { display: none; }
            .merge-section { text-align: center; padding-top: 40px; margin-top: 40px; border-top: 2px dashed #bdc3c7; }
        </style>
    </head>
    <body>
        <div class="header">
            <h1>✍️ AI Publisher Pro (2-in-1)</h1>
            <p>เลือกโหมดการทำงานของคุณ</p>
        </div>
        
        <div class="container" style="text-align: center;">
            <div style="display: flex; justify-content: space-between; margin-bottom: 30px;">
                <button class="btn-mode" id="btn-mode-format" onclick="selectMode('formatter')">
                    📝 <b>มีต้นฉบับแล้ว</b><br><span style="font-size:14px; font-weight:normal;">(ให้ AI ช่วยจัดหน้า + ทำปก)</span>
                </button>
                <button class="btn-mode" id="btn-mode-ghost" onclick="selectMode('ghostwriter')">
                    ✍️ <b>เริ่มจากศูนย์</b><br><span style="font-size:14px; font-weight:normal;">(ให้ AI ช่วยเขียนให้ทั้งเล่ม)</span>
                </button>
            </div>

            <div id="mode-formatter">
                <h2>โหมดจัดหน้าต้นฉบับอัตโนมัติ</h2>
                <form action="/format_document/" enctype="multipart/form-data" method="post" style="text-align: left; background: #fdfefe; padding: 20px; border-radius: 10px; border: 1px solid #ecf0f1;">
                    <div class="form-group">
                        <label>1. อัปโหลดต้นฉบับ (ไฟล์ Word .docx):</label>
                        <input name="file" type="file" accept=".docx" required>
                    </div>
                    <div class="form-row">
                        <div class="form-group">
                            <label>2. เลือกขนาดกระดาษ:</label>
                            <select name="page_size" required>
                                <option value="A4">📖 A4 (มาตรฐาน)</option>
                                <option value="A5" selected>📱 A5 (พ็อกเก็ตบุ๊ก / E-book)</option>
                            </select>
                        </div>
                        <div class="form-group">
                            <label>3. ธีมสีหัวข้อ:</label>
                            <select name="theme_color" required>
                                <option value="Classic">⚫ Classic (เทาเข้ม-ดำ)</option>
                                <option value="Elegant">🔵 Elegant (น้ำเงินกรมท่า)</option>
                                <option value="Earth">🟤 Earth Tone (น้ำตาลเข้ม)</option>
                                <option value="Pastel">🔴 Pastel (ชมพูตุ่น)</option>
                            </select>
                        </div>
                    </div>
                    <button type="submit" style="background-color: #3498db;">✨ เสก E-book พร้อมรับ Prompt หน้าปก</button>
                </form>

                <div class="merge-section">
                    <div class="step-tag" style="background:#27ae60;">ขั้นตอนสุดท้าย</div>
                    <h2 style="color:#27ae60; margin-top:0;">ประกอบร่างหน้าปก</h2>
                    <form action="/merge_cover/" enctype="multipart/form-data" method="post" style="max-width:500px; margin: 0 auto; text-align: left;">
                        <div class="form-group"><label>1. อัปโหลด Word (เนื้อหาที่จัดหน้าแล้ว):</label><input name="doc_file" type="file" accept=".docx" required></div>
                        <div class="form-group"><label>2. อัปโหลดรูปหน้าปก (JPG / PNG):</label><input name="image_file" type="file" accept="image/jpeg, image/png" required></div>
                        <div class="form-group">
                            <label>3. ขนาดกระดาษ:</label>
                            <select name="page_size" required><option value="A4">📖 A4</option><option value="A5" selected>📱 A5</option></select>
                        </div>
                        <button type="submit" class="btn-success">🖼️ ประกอบร่างหนังสือพร้อมขาย</button>
                    </form>
                </div>
            </div>

            <div id="mode-ghostwriter" style="text-align: left;">
                <div id="step1">
                    <div class="step-tag">ขั้นตอนที่ 1</div>
                    <h2 style="margin-top:0;">ตั้งค่าโปรเจกต์หนังสือ</h2>
                    <div class="form-row">
                        <div class="form-group"><label>หมวดหมู่:</label><select id="genre"><option value="พัฒนาตนเอง">📈 พัฒนาตนเอง</option><option value="จิตวิทยา">🧠 จิตวิทยา</option><option value="การเงิน">💰 การเงิน / ธุรกิจ</option><option value="ฮาวทู">🛠️ How-to</option></select></div>
                        <div class="form-group"><label>ภาษา:</label><select id="language"><option value="ภาษาไทย">🇹🇭 ภาษาไทย</option><option value="English">🇺🇸 English</option><option value="Chinese (Simplified)">🇨🇳 中文</option></select></div>
                    </div>
                    <div class="form-row">
                        <div class="form-group"><label>จำนวนบท:</label><input type="number" id="chapter_count" min="3" max="20" value="8"></div>
                        <div class="form-group"><label>สไตล์การเขียน:</label><select id="tone"><option value="เป็นทางการและน่าเชื่อถือ">👔 เป็นทางการ</option><option value="เป็นกันเอง สนุกสนาน">😊 เป็นกันเอง</option><option value="สร้างแรงบันดาลใจ นุ่มนวล">✨ สร้างแรงบันดาลใจ</option><option value="ดุดัน แบบไลฟ์โค้ช">🔥 ดุดัน ปลุกพลัง</option></select></div>
                    </div>
                    <div class="form-group" style="margin-bottom: 20px;">
                        <label>แก่นเรื่อง (Theme):</label>
                        <textarea id="theme" placeholder="เช่น เงินอยู่ในอากาศ ยุคนี้เรียนรู้จาก AI..."></textarea>
                    </div>
                    <button onclick="generateOutline()" id="btn-outline">✨ สร้างโครงเรื่องและสารบัญ <span class="loader" id="loader-outline"></span></button>
                </div>

                <div id="step2" style="display:none;">
                    <div class="step-tag" style="margin-top:40px;">ขั้นตอนที่ 2</div>
                    <h2>สั่ง AI เขียนเนื้อหาทีละบท</h2>
                    <div id="chapters-container"></div>
                </div>

                <div id="step3" style="display:none; text-align: center;">
                    <div class="step-tag" style="margin-top:40px; background:#f39c12;">ขั้นตอนที่ 3</div>
                    <h2 style="color:#f39c12;">ฝ่ายการตลาด & ปรับแต่งรูปเล่ม</h2>
                    <button class="btn-warning" onclick="generateMarketing()" id="btn-marketing">💡 ให้ AI เสนอชื่อหนังสือ & คำโปรย <span class="loader" id="loader-marketing"></span></button>
                    <div id="marketing-result" class="marketing-box" style="text-align: left;"></div>
                    <div class="form-row" style="margin-top: 30px;">
                        <div class="form-group"><label>ตั้งชื่อหนังสือ:</label><input type="text" id="book-title" placeholder="พิมพ์ชื่อหนังสือที่นี่..."></div>
                        <div class="form-group"><label>นามปากกา:</label><input type="text" id="author-name" placeholder="เช่น Noovee"></div>
                    </div>
                    <div class="form-row">
                        <div class="form-group"><label>ขนาดกระดาษ:</label><select id="page_size_gw"><option value="A4">📖 A4</option><option value="A5" selected>📱 A5</option></select></div>
                        <div class="form-group"><label>ธีมสี:</label><select id="theme_color_gw"><option value="Classic">⚫ Classic</option><option value="Elegant">🔵 Elegant</option><option value="Earth">🟤 Earth Tone</option><option value="Pastel">🔴 Pastel</option></select></div>
                    </div>
                    <button class="btn-success" onclick="compileBook()" id="btn-compile">📕 1. สั่งรวมเล่มและคลีนฟอร์แมต <span class="loader" id="loader-compile"></span></button>
                    <div id="download-link" style="margin-top: 20px; font-size: 18px;"></div>
                </div>

                <div class="merge-section">
                    <div class="step-tag" style="background:#27ae60;">ขั้นตอนที่ 4</div>
                    <h2 style="color:#27ae60; margin-top:0;">ประกอบร่างหน้าปก</h2>
                    <form action="/merge_cover/" enctype="multipart/form-data" method="post" style="max-width:500px; margin: 0 auto; text-align: left;">
                        <div class="form-group"><label>1. อัปโหลด Word (เนื้อหาที่โหลดมาเมื่อกี้):</label><input name="doc_file" type="file" accept=".docx" required></div>
                        <div class="form-group"><label>2. อัปโหลดรูปหน้าปก (JPG / PNG):</label><input name="image_file" type="file" accept="image/jpeg, image/png" required></div>
                        <div class="form-group">
                            <label>3. ขนาดกระดาษ:</label>
                            <select name="page_size" required><option value="A4">📖 A4</option><option value="A5" selected>📱 A5</option></select>
                        </div>
                        <button type="submit" class="btn-success">🖼️ 2. ประกอบร่างหนังสือพร้อมขาย</button>
                    </form>
                </div>
            </div>
        </div>

        <script>
            function selectMode(mode) {
                document.getElementById('btn-mode-format').classList.remove('active');
                document.getElementById('btn-mode-ghost').classList.remove('active');
                document.getElementById('mode-formatter').style.display = 'none';
                document.getElementById('mode-ghostwriter').style.display = 'none';
                
                if(mode === 'formatter') {
                    document.getElementById('btn-mode-format').classList.add('active');
                    document.getElementById('mode-formatter').style.display = 'block';
                } else {
                    document.getElementById('btn-mode-ghost').classList.add('active');
                    document.getElementById('mode-ghostwriter').style.display = 'block';
                }
            }

            // --- โค้ดส่วนของ Ghostwriter (V.2) ---
            let bookChapters = [];
            let isWriting = false; 

            async function generateOutline() {
                const genre = document.getElementById('genre').value;
                const theme = document.getElementById('theme').value;
                const language = document.getElementById('language').value;
                const chapterCount = document.getElementById('chapter_count').value;
                const tone = document.getElementById('tone').value;

                if(!theme) return alert("กรุณาพิมพ์แก่นเรื่องก่อนครับ!");

                document.getElementById('btn-outline').disabled = true;
                document.getElementById('loader-outline').style.display = "inline-block";

                const response = await fetch('/api/outline', {
                    method: 'POST',
                    headers: {'Content-Type': 'application/json'},
                    body: JSON.stringify({genre, theme, language, chapter_count: parseInt(chapterCount), tone})
                });
                
                const data = await response.json();
                bookChapters = data.outline.map(title => ({ title: title, content: "" }));
                
                renderChapters();
                document.getElementById('step2').style.display = "block";
                document.getElementById('step3').style.display = "block";
                document.getElementById('btn-outline').disabled = false;
                document.getElementById('loader-outline').style.display = "none";
            }

            function renderChapters() {
                const container = document.getElementById('chapters-container');
                container.innerHTML = "";
                bookChapters.forEach((chapter, index) => {
                    const html = `
                        <div class="chapter-card">
                            <h3>${chapter.title}</h3>
                            <label>บรีฟภาพในหัวให้ AI:</label>
                            <textarea id="vision-${index}" placeholder="พิมพ์ความต้องการของคุณที่นี่..."></textarea>
                            <button onclick="writeChapter(${index})" id="btn-write-${index}" style="margin-top: 10px; background-color: #3498db;">✍️ ให้ AI เขียนบทนี้</button>
                            <textarea class="chapter-content" id="content-${index}" placeholder="ผลลัพธ์..."></textarea>
                        </div>
                    `;
                    container.innerHTML += html;
                });
            }

            async function writeChapter(index) {
                if (isWriting) return alert("⏳ ให้ AI เขียนทีละบทนะครับ!");

                const genre = document.getElementById('genre').value;
                const theme = document.getElementById('theme').value;
                const language = document.getElementById('language').value;
                const tone = document.getElementById('tone').value;
                const chapterTitle = bookChapters[index].title;
                const userVision = document.getElementById(`vision-${index}`).value;

                const btn = document.getElementById(`btn-write-${index}`);
                const originalText = btn.innerHTML;
                
                isWriting = true;
                btn.disabled = true;
                btn.style.backgroundColor = "#e67e22";
                
                let timeLeft = 15;
                btn.innerHTML = `⏳ AI กำลังรังสรรค์ผลงาน... (${timeLeft}s)`;
                
                const countdownInterval = setInterval(() => {
                    timeLeft -= 1;
                    if (timeLeft > 0) btn.innerHTML = `⏳ AI กำลังรังสรรค์ผลงาน... (${timeLeft}s)`;
                    else { btn.innerHTML = `✨ กำลังเรียบเรียง...`; clearInterval(countdownInterval); }
                }, 1000);

                try {
                    const minWaitPromise = new Promise(resolve => setTimeout(resolve, 15000));
                    const fetchPromise = fetch('/api/chapter', {
                        method: 'POST',
                        headers: {'Content-Type': 'application/json'},
                        body: JSON.stringify({genre, theme, language, tone, chapter_title: chapterTitle, user_vision: userVision})
                    });

                    const [response] = await Promise.all([fetchPromise, minWaitPromise]);
                    const data = await response.json();
                    
                    const contentBox = document.getElementById(`content-${index}`);
                    contentBox.value = data.content;
                    contentBox.style.display = "block";
                    contentBox.style.height = "auto";
                    contentBox.style.height = (contentBox.scrollHeight) + "px";

                    btn.style.backgroundColor = "#27ae60"; 
                    btn.innerHTML = `✅ เขียนบทนี้สำเร็จ!`;
                } catch (error) {
                    btn.style.backgroundColor = "#e74c3c";
                    btn.innerHTML = `❌ เกิดข้อผิดพลาด กรุณากดใหม่`;
                } finally {
                    clearInterval(countdownInterval);
                    isWriting = false;
                    setTimeout(() => {
                        if(btn.innerHTML.includes("สำเร็จ")) {
                            btn.innerHTML = `✍️ สั่งเขียนใหม่อีกครั้ง`;
                            btn.style.backgroundColor = "#3498db"; 
                        } else { btn.innerHTML = originalText; }
                        btn.disabled = false;
                    }, 4000);
                }
            }

            async function generateMarketing() {
                const genre = document.getElementById('genre').value;
                const theme = document.getElementById('theme').value;
                const language = document.getElementById('language').value;
                const outline = bookChapters.map(ch => ch.title);

                const btn = document.getElementById('btn-marketing');
                btn.disabled = true;
                document.getElementById('loader-marketing').style.display = "inline-block";

                const response = await fetch('/api/marketing', {
                    method: 'POST',
                    headers: {'Content-Type': 'application/json'},
                    body: JSON.stringify({genre, theme, language, outline})
                });

                const data = await response.json();
                const resultBox = document.getElementById('marketing-result');
                resultBox.innerHTML = "<b>🎯 แผนการตลาดจาก AI:</b><br><br>" + data.marketing_plan;
                resultBox.style.display = "block";

                btn.disabled = false;
                document.getElementById('loader-marketing').style.display = "none";
            }

            async function compileBook() {
                const title = document.getElementById('book-title').value || "My E-Book";
                const author = document.getElementById('author-name').value || "";
                const pageSize = document.getElementById('page_size_gw').value;
                const themeColor = document.getElementById('theme_color_gw').value;
                
                const finalChapters = bookChapters.map((ch, i) => {
                    const editedContent = document.getElementById(`content-${i}`) ? document.getElementById(`content-${i}`).value : "";
                    return { title: ch.title, content: editedContent };
                });

                document.getElementById('btn-compile').disabled = true;
                document.getElementById('loader-compile').style.display = "inline-block";

                const response = await fetch('/api/compile', {
                    method: 'POST',
                    headers: {'Content-Type': 'application/json'},
                    body: JSON.stringify({ title: title, author_name: author, page_size: pageSize, theme_color: themeColor, chapters: finalChapters })
                });

                const data = await response.json();
                
                document.getElementById('download-link').innerHTML = `
                    <span style="color: #27ae60; font-weight:bold;">✅ จัดหน้าสำเร็จ!</span><br>
                    <a href="/download/${data.filename}" style="display:inline-block; margin-top:10px; padding: 10px 20px; background: #8e44ad; color: white; border-radius: 5px; text-decoration: none;">📥 1. ดาวน์โหลดไฟล์ Word ของคุณ</a>
                `;

                document.getElementById('btn-compile').disabled = false;
                document.getElementById('loader-compile').style.display = "none";
            }
        </script>
    </body>
    </html>
    """
    return html_content

# --- API โหมด FORMATTER (V.1): จัดหน้าเอกสารเดิม ---
@app.post("/format_document/", response_class=HTMLResponse)
async def format_document(file: UploadFile = File(...), page_size: str = Form(...), theme_color: str = Form(...)):
    contents = await file.read()
    doc = docx.Document(io.BytesIO(contents))
    
    full_text = []
    for para in doc.paragraphs:
        if para.text.strip() != "": full_text.append(para.text)
            
    all_text = "\n\n".join(full_text)
    
    # ให้ AI จัดหน้าและเกลาคำ
    format_prompt = f"""
    คุณคือบรรณาธิการมืออาชีพ จัดเรียงข้อความต่อไปนี้สำหรับทำ E-book 
    ห้ามอธิบายเพิ่ม ห้ามใช้เครื่องหมาย (*) ในการเน้นคำเด็ดขาด ใส่ [TITLE] หน้าหัวข้อหลัก และ [SUB] หน้าหัวข้อย่อย\n\n{all_text}
    """
    format_response = model.generate_content(format_prompt)
    ai_formatted_text = format_response.text.replace('*', '') # ดักลบ * อีกชั้น
    
    cover_prompt_instruction = f"จากข้อความต่อไปนี้ จงเขียน Prompt ภาษาอังกฤษไม่เกิน 30 คำ สั่ง AI วาดหน้าปกหนังสือ:\n{all_text[:1000]}"
    cover_response = model.generate_content(cover_prompt_instruction)
    ai_cover_prompt = cover_response.text.strip().replace('"', '').replace('*', '') 
    
    new_doc = docx.Document()
    style_normal = new_doc.styles['Normal']
    style_h1 = new_doc.styles['Heading 1']
    style_h2 = new_doc.styles['Heading 2']

    # นำสไตล์ V.2 (ฟอนต์ + สี) มาปรับใช้กับ V.1 ด้วย
    set_style(style_normal, 'Arial', theme_color, is_heading=False)
    set_style(style_h1, 'Georgia', theme_color, is_heading=True)
    set_style(style_h2, 'Georgia', theme_color, is_heading=True)
    
    for section in new_doc.sections:
        apply_page_margins(section, page_size)
        if page_size == "A5":
            style_normal.font.size = Pt(14); style_h1.font.size = Pt(22); style_h2.font.size = Pt(16)
        else:
            style_normal.font.size = Pt(12); style_h1.font.size = Pt(20); style_h2.font.size = Pt(14)

    new_doc.add_heading('E-book ฉบับจัดหน้าโดย AI', level=0)
    new_doc.add_paragraph(f"<<< หน้าต่างนี้เว้นไว้สำหรับสารบัญอัตโนมัติ >>>")
    new_doc.add_page_break()
    
    is_first_title = True
    for line in ai_formatted_text.split('\n'):
        line = line.strip()
        if not line: continue
        if line.startswith("[TITLE]"):
            if not is_first_title: new_doc.add_page_break() 
            new_doc.add_heading(line.replace("[TITLE]", "").strip(), level=1)
            is_first_title = False
        elif line.startswith("[SUB]"):
            new_doc.add_heading(line.replace("[SUB]", "").strip(), level=2)
        else:
            new_doc.add_paragraph(line)
    
    output_filename = f"AI_Formatted_{file.filename}"
    new_doc.save(output_filename)
    
    success_html = f"""
    <!DOCTYPE html>
    <html lang="th">
    <head><meta charset="UTF-8"><title>จัดหน้าสำเร็จ!</title>
    <style>body {{ font-family: sans-serif; background: #f0f2f5; display: flex; justify-content: center; align-items: center; height: 100vh; margin:0;}} .card {{ background: white; padding: 40px; border-radius: 15px; box-shadow: 0 10px 20px rgba(0,0,0,0.1); text-align: center; max-width: 600px; }} .prompt-box {{ background: #f8f9fa; border-left: 5px solid #8e44ad; padding: 20px; text-align: left; margin: 20px 0; }} a.btn {{ display: inline-block; background: #8e44ad; color: white; text-decoration: none; padding: 15px 30px; border-radius: 30px; font-weight: bold; }}</style>
    </head><body><div class="card">
        <h1 style="color:#2ecc71;">🎉 จัดหน้าต้นฉบับสำเร็จ!</h1>
        <p>นำ Prompt ด้านล่างนี้ไปให้ AI วาดรูปหน้าปกได้เลยครับ</p>
        <div class="prompt-box"><b>Prompt วาดปก:</b><br><br>{ai_cover_prompt}</div>
        <a href="/download/{output_filename}" class="btn">📥 ดาวน์โหลดไฟล์ Word เพื่อไปประกอบปก</a>
        <br><br><a href="/" style="color:#7f8c8d;">กลับไปหน้าหลัก</a>
    </div></body></html>
    """
    return HTMLResponse(content=success_html)

# --- API โหมด GHOSTWRITER (V.2) ---
@app.post("/api/outline")
async def generate_outline(req: OutlineRequest):
    prompt = f"""
    คุณคือนักเขียนระดับเบสต์เซลเลอร์ หมวดหมู่: {req.genre}
    เขียนเป็นภาษา: {req.language}
    แก่นเรื่อง (Theme): {req.theme}
    สไตล์และโทนการเขียน: {req.tone}
    
    จงวางโครงเรื่องและสร้างชื่อสารบัญสำหรับหนังสือเล่มนี้ จำนวน {req.chapter_count} บท ให้ตรงกับภาษาที่เลือก
    
    กฎเหล็ก: ตอบกลับมาเป็นโครงสร้าง JSON Array เท่านั้น ห้ามมีข้อความอื่นปน เช่น:
    [
        "Chapter 1: The Beginning",
        "Chapter 2: The Journey"
    ]
    """
    response = model.generate_content(prompt)
    try:
        text = response.text
        start = text.find('[')
        end = text.rfind(']') + 1
        json_str = text[start:end]
        outlineList = json.loads(json_str)
        return {"outline": outlineList}
    except Exception as e:
        return {"outline": [f"Chapter {i+1}" for i in range(req.chapter_count)]}

@app.post("/api/chapter")
async def write_chapter(req: ChapterRequest):
    prompt = f"""
    คุณคือนักเขียนระดับเบสต์เซลเลอร์ หมวดหมู่: {req.genre}
    กำลังเขียนหนังสือเกี่ยวกับ: {req.theme}
    สไตล์และโทนการเขียน: {req.tone}
    ภาษาที่ต้องใช้เขียน: {req.language}
    
    หน้าที่ของคุณคือเขียนเนื้อหาสำหรับบท: "{req.chapter_title}"
    บรีฟเพิ่มเติมจากผู้เขียนหลัก: "{req.user_vision}"
    
    กฎเหล็ก: 
    1. เขียนด้วยภาษา {req.language} ล้วนๆ อย่างสละสลวย 
    2. ห้ามใช้เครื่องหมายดอกจัน (*) หรือ (#) ในการเน้นคำเด็ดขาด ให้พิมพ์ข้อความแบบธรรมดา
    3. ห้ามเกริ่นนำ พิมพ์เฉพาะเนื้อหาบทความเท่านั้น
    """
    try:
        response = model.generate_content(prompt)
        content = response.text.strip().replace('*', '').replace('#', '')
        return {"content": content}
    except Exception as e:
        return {"content": f"❌ AI ขอพักหายใจสักครู่นะครับ!\n\n💡 คำแนะนำ: กดปุ่มสั่งเขียนใหม่อีกครั้งได้เลยครับ"}

@app.post("/api/marketing")
async def generate_marketing(req: MarketingRequest):
    prompt = f"""
    คุณคือนักการตลาดมือทองของสำนักพิมพ์
    หมวดหมู่หนังสือ: {req.genre}
    แก่นเรื่อง: {req.theme}
    ภาษาของหนังสือ: {req.language}
    สารบัญ: {', '.join(req.outline)}
    
    จงวิเคราะห์ข้อมูลและเสนอ:
    1. "ชื่อหนังสือ" ที่ดึงดูดใจ 3 ชื่อ (เป็นภาษา {req.language})
    2. "คำโปรย (Blurb)" สำหรับปกหลังที่อ่านแล้วกระตุ้นความอยากซื้อ (เป็นภาษา {req.language})
    3. "Prompt ภาษาอังกฤษ" ไม่เกิน 30 คำ สำหรับสั่ง AI วาดภาพหน้าปก
    """
    try:
        response = model.generate_content(prompt)
        return {"marketing_plan": response.text.strip().replace('*', '')}
    except Exception as e:
        return {"marketing_plan": "ระบบขัดข้องชั่วคราว กรุณากดปุ่มใหม่อีกครั้งครับ"}

@app.post("/api/compile")
async def compile_book(req: CompileRequest):
    new_doc = docx.Document()
    style_normal = new_doc.styles['Normal']
    style_h1 = new_doc.styles['Heading 1']

    set_style(style_normal, 'Arial', req.theme_color, is_heading=False)    
    set_style(style_h1, 'Georgia', req.theme_color, is_heading=True)      
    
    for section in new_doc.sections:
        apply_page_margins(section, req.page_size)
        if req.page_size == "A5":
            style_normal.font.size = Pt(14); style_h1.font.size = Pt(22)
        else:
            style_normal.font.size = Pt(12); style_h1.font.size = Pt(20)

    title_para = new_doc.add_heading(req.title, level=0)
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if req.author_name:
        author_para = new_doc.add_paragraph(f"เขียนโดย: {req.author_name}")
        author_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        author_para.style.font.size = Pt(16)
    
    new_doc.add_page_break()
    new_doc.add_paragraph(f"<<< หน้าต่างนี้เว้นไว้สำหรับสารบัญอัตโนมัติ >>>")
    new_doc.add_page_break()

    for chapter in req.chapters:
        clean_content = chapter['content'].replace('*', '').replace('#', '').strip()
        if not clean_content: continue
        
        new_doc.add_heading(chapter['title'].replace('*', ''), level=1)
        for para in clean_content.split('\n'):
            if para.strip(): 
                new_doc.add_paragraph(para.strip())
        new_doc.add_page_break()

    filename = f"{req.title.replace(' ', '_')}_Content.docx"
    new_doc.save(filename)
    return {"filename": filename}

# --- API 4 (ใช้ร่วมกัน): ประกอบร่างหน้าปก ---
@app.post("/merge_cover/", response_class=HTMLResponse)
async def merge_cover(doc_file: UploadFile = File(...), image_file: UploadFile = File(...), page_size: str = Form(...)):
    doc_contents = await doc_file.read()
    img_contents = await image_file.read()

    doc = docx.Document(io.BytesIO(doc_contents))

    cover_para = doc.add_paragraph()
    doc.element.body.insert(0, cover_para._element)
    cover_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    run = cover_para.add_run()
    img_stream = io.BytesIO(img_contents)

    try:
        if page_size == "A5":
            run.add_picture(img_stream, width=Mm(130)) 
        else:
            run.add_picture(img_stream, width=Mm(170))
    except Exception as e:
        return HTMLResponse(content=f"""
            <div style="font-family: sans-serif; text-align: center; padding: 50px; background: #f0f2f5; height: 100vh;">
                <h2 style="color: #e74c3c;">❌ อัปโหลดรูปไม่สำเร็จ (ต้องเป็น .JPG หรือ .PNG เท่านั้น)</h2>
                <a href="/" style="padding: 10px 20px; background: #e74c3c; color: white; text-decoration: none; border-radius: 5px;">กลับไปลองใหม่</a>
            </div>
        """)

    run.add_break(WD_BREAK.PAGE)
    output_filename = f"Final_Book_{doc_file.filename}"
    doc.save(output_filename)

    success_html = f"""
    <!DOCTYPE html>
    <html lang="th">
    <head><meta charset="UTF-8"><title>ประกอบร่างสำเร็จ!</title>
    <style>body {{ font-family: sans-serif; background: #f0f2f5; display: flex; justify-content: center; align-items: center; height: 100vh; margin: 0; }} .card {{ background: white; padding: 40px; border-radius: 15px; box-shadow: 0 10px 20px rgba(0,0,0,0.1); text-align: center; max-width: 600px; }} a.btn {{ display: inline-block; background: #27ae60; color: white; text-decoration: none; padding: 15px 30px; border-radius: 30px; font-weight: bold; margin-top:20px; }}</style>
    </head><body><div class="card">
        <h1 style="color:#27ae60;">📕 ประกอบร่างหน้าปกสำเร็จแล้ว!</h1>
        <p>คุณสามารถดาวน์โหลดหนังสือฉบับสมบูรณ์ไปเปิดใน Word เพื่อสร้างสารบัญและเซฟเป็น PDF เพื่อวางขายได้เลยครับ!</p>
        <a href="/download/{output_filename}" class="btn">📥 ดาวน์โหลดหนังสือฉบับสมบูรณ์</a>
        <br><br><a href="/" style="color:#7f8c8d; text-decoration:underline;">กลับไปหน้าหลักเพื่อสร้างเล่มใหม่</a>
    </div></body></html>
    """
    return HTMLResponse(content=success_html)

@app.get("/download/{filename}")
def download_file(filename: str):
    return FileResponse(path=filename, filename=filename, media_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document')