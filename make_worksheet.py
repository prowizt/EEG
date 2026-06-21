import os
import re
import datetime
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def is_keyword_title(text):
    """지문, 테스트 등 학원에서 쓰는 제목 키워드를 찾아내는 고성능 센서"""
    pattern = r'^[^a-zA-Z0-9가-힣]*(chapter|unit|lesson|part|test|practice|exercise|지문|테스트|q)\s*\d*'
    return bool(re.search(pattern, text.strip().lower()))

def is_title_block(block):
    """이 덩어리가 제목인지 아닌지 최종 판별"""
    if len(block) >= 80: 
        return False
    if is_keyword_title(block): 
        return True
    if not re.search(r'[.!?,"\'“\]]$', block.strip()): 
        return True
    return False

def unwrap_text(raw_text):
    """PDF 강제 줄바꿈 복구 + 마침표 없는 제목까지 강제 분리 수술 엔진"""
    raw_text = raw_text.replace('\u200b', '').replace('\ufeff', '').replace('\xa0', ' ')
    lines = raw_text.split('\n')
    unwrapped = []
    current = []

    for line in lines:
        s = line.strip()
        if not s: 
            if current:
                unwrapped.append(" ".join(current))
                current = []
            unwrapped.append("") 
            continue

        if is_keyword_title(s):
            # 🚨 [핵심 패치] 마침표가 있든 없든 (예: "지문11.", "지문11 ") 
            # 키워드+숫자 뒤에 띄어쓰기 후 대문자로 본문이 시작되면 무조건 분리!
            pattern = r'^([^a-zA-Z0-9가-힣]*(?:chapter|unit|lesson|part|test|practice|exercise|지문|테스트|q)\s*\d*[\.\-\)\]]*)\s+(?=[A-Z가-힣"\'“])'
            match = re.match(pattern, s, flags=re.IGNORECASE)
            
            if match: 
                title_part = match.group(1).strip()
                body_part = s[match.end(1):].strip()

                if current:
                    unwrapped.append(" ".join(current))
                    current = []

                unwrapped.append(title_part) # 마침표 없는 "지문11"도 완벽 구출!
                current.append(body_part)
                continue
            
            # 마침표/기호가 없더라도 길이가 길면 띄어쓰기 기준으로 한 번 더 강제 분리
            elif len(s) > 50:
                match2 = re.search(r'\s+(?=[A-Z"\'“])', s)
                if match2 and match2.start() < 30:
                    split_idx = match2.start()
                    unwrapped.append(s[:split_idx].strip())
                    current.append(s[split_idx:].strip())
                    continue

            # 이미 줄바꿈이 잘 되어 있어서 들러붙은 본문이 없다면 전체가 제목!
            if current:
                unwrapped.append(" ".join(current))
                current = []
            unwrapped.append(s)
            continue

        current.append(s)

    if current:
        unwrapped.append(" ".join(current))

    return "\n".join(unwrapped)

def main():
    print("=" * 60)
    print(" 📝 영어 해석 연습지 자동 생성 시스템 (마침표 프리 완벽 패치)")
    print("=" * 60)

    exam_title = input("\n💡 생성할 연습지의 제목을 입력해 주세요: ").strip() or "해석연습지"

    today_str = datetime.date.today().isoformat()
    folder_name = f"{today_str}-{exam_title}"
    if not os.path.exists(folder_name):
        os.makedirs(folder_name)
        print(f"📁 저장 폴더 생성: {folder_name}")

    try:
        with open("지문파일.txt", "r", encoding="utf-8") as f:
            source_text = f.read()
    except FileNotFoundError:
        print("\n❌ '지문파일.txt'를 찾을 수 없습니다. 파일이 같은 폴더에 있는지 확인해 주세요.")
        return

    print("\n🚀 문맥과 길이를 분석하여 최적의 여백을 계산 중입니다...")

    template_name = "양식지.docx"
    doc = Document(template_name) if os.path.exists(template_name) else Document()

    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title_para.add_run(exam_title)
    title_run.bold = True
    title_run.font.size = Pt(18)
    doc.add_paragraph() 

    # 1. 텍스트 정화 및 분리 수술 (마침표 없는 제목도 분리)
    clean_text = unwrap_text(source_text)
    
    # 2. 빈 줄 기준으로 블록 나누기
    blocks = re.split(r'\n\s*\n', clean_text.strip())

    for block in blocks:
        block = block.strip()
        if not block:
            continue

        # 🚨 1단 기어: 확실한 제목은 굵은 글씨 + 1줄 띄움
        if is_title_block(block):
            print(f"   🔖 [제목 완벽 분리 성공! 1줄만 띄웁니다] : {block}")
            para = doc.add_paragraph()
            run = para.add_run(block)
            run.bold = True
            doc.add_paragraph() 
        else:
            # 본문 문단 -> 마침표 기준으로 문장 쪼개기
            sentences = re.split(r'(?<=[.!?])\s+(?=[A-Z"\'“\d])', block)
            
            for sentence in sentences:
                sentence = sentence.strip()
                if sentence:
                    if is_keyword_title(sentence) and len(sentence) < 40:
                        print(f"   🔖 [숨은 제목 구출 성공! 1줄만 띄웁니다] : {sentence}")
                        para = doc.add_paragraph()
                        run = para.add_run(sentence)
                        run.bold = True
                        doc.add_paragraph()
                    else:
                        doc.add_paragraph(sentence)
                        
                        # 🚨 2단 & 3단 기어
                        if len(sentence) >= 60:
                            doc.add_paragraph()
                            doc.add_paragraph()
                            doc.add_paragraph()
                        else:
                            doc.add_paragraph()
                            doc.add_paragraph()

    filename = os.path.join(folder_name, f"{exam_title}_해석연습지.docx")
    doc.save(filename)
    
    print(f"\n✨ 작업 완료! '{folder_name}' 폴더에 완벽한 3단 맞춤 여백 연습지가 생성되었습니다.")

if __name__ == "__main__":
    main()