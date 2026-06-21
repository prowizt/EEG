import os
import re
import time
import datetime
from dotenv import load_dotenv
from google import genai
from google.genai import types
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

# --- 환경 변수에서 API 키 로드 ---
load_dotenv()
client = None # client는 main 함수 내에서 API 키 선택 후 초기화됩니다.

# --- 일일 사용량 카운터 함수 ---
def track_daily_usage(model_name):
    log_file = ".api_usage_log.txt"
    today_str = datetime.date.today().isoformat()
    usage_count = 0
    
    if os.path.exists(log_file):
        with open(log_file, "r", encoding="utf-8") as f:
            lines = f.readlines()
            for line in lines:
                data = line.strip().split(",")
                if len(data) == 3 and data[0] == today_str and data[1] == model_name:
                    usage_count = int(data[2])
    
    usage_count += 1
    
    with open(log_file, "w", encoding="utf-8") as f:
        f.write(f"{today_str},{model_name},{usage_count}")
        
    return usage_count

# --- 클리닝 및 워드 생성 함수 ---
def clean_markdown_artifacts(text):
    if not text: return ""
    text = text.replace("```text", "").replace("```html", "").replace("```", "").replace("**", "")
    text = re.sub(r'-{3,}', '', text)
    text = re.sub(r'#{1,}', '', text)
    text = re.sub(r'\[Part\s*[12][^\]]*\]', '', text, flags=re.IGNORECASE)
    text = re.sub(r'\n{3,}', '\n\n', text)
    return text.strip()

def add_text_to_doc(doc, content):
    content = clean_markdown_artifacts(content)
    paragraphs = content.split('\n')
    for p_text in paragraphs:
        if not p_text.strip():
            doc.add_paragraph()
            continue
        paragraph = doc.add_paragraph()
        parts = re.split(r'<u>(.*?)</u>', p_text)
        for i, part in enumerate(parts):
            if not part: continue
            run = paragraph.add_run(part)
            if i % 2 == 1: 
                run.underline = True
                run.bold = True

def save_document(title, content, filename, template_name="양식지.docx"):
    doc = Document(template_name) if os.path.exists(template_name) else Document()
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title_para.add_run(title)
    title_run.bold = True
    title_run.font.size = Pt(18)
    doc.add_paragraph()
    add_text_to_doc(doc, content)
    doc.save(filename)
    print(f"✅ {os.path.basename(filename)} 저장 완료!")

# --- API 호출 도우미 함수 ---
def call_gemini(prompt, instruction, model_name, is_review=False):
    max_retries = 3 # 🚨 503 에러 튕김 방지: 초안/검수 상관없이 무조건 3회 끈질기게 재시도!
    for attempt in range(max_retries):
        try:
            temp = 0.3 if is_review else 0.7
            response = client.models.generate_content(
                model=model_name,
                contents=prompt,
                config=types.GenerateContentConfig(
                    system_instruction=instruction,
                    temperature=temp,
                    max_output_tokens=8192 
                )
            )
            time.sleep(2)
            return response.text
        except Exception as e:
            error_msg = str(e)
            if "503" in error_msg or "429" in error_msg:
                if attempt < max_retries - 1:
                    print(f"   ⚠️ 서버 일시 지연({attempt+1}/{max_retries}). 5초 후 재시도합니다...")
                    time.sleep(5)
                    continue
            raise e
    return None

# --- 메인 실행 함수 ---
def main():
    global client
    print("=" * 60)
    print(" 🏫 고등학교 영어 변형문제 자동 출제 시스템 (지문 누락 방지 패치)")
    print("=" * 60)
    
    exam_title = input("\n💡 생성할 시험지의 제목을 입력해 주세요: ").strip() or "영어_변형문제"

    print("\n[ API 키 선택 ]")
    print("1. 무료 키 사용")
    print("2. 유료 키 사용")
    key_choice = input("👉 번호를 선택하세요 (1~2): ").strip()
    
    if key_choice == '2':
        GOOGLE_API_KEY = os.getenv("GEMINI_API_KEY_PAID")
        is_paid = True
    else:
        GOOGLE_API_KEY = os.getenv("GEMINI_API_KEY_FREE")
        is_paid = False

    # .env 파일에서 직접 파싱하는 Fallback 로직 (따옴표 제거 포함)
    if not GOOGLE_API_KEY or "여기에_" in GOOGLE_API_KEY:
        try:
            with open(".env", "r", encoding="utf-8") as f:
                lines = f.readlines()
                target_key = "GEMINI_API_KEY_PAID" if is_paid else "GEMINI_API_KEY_FREE"
                for line in lines:
                    if line.startswith(target_key):
                        val = line.split("=", 1)[1].strip().strip('\'"')
                        if val and "여기에_" not in val:
                            GOOGLE_API_KEY = val
                            break
        except FileNotFoundError:
            pass

    if not GOOGLE_API_KEY or "여기에_" in GOOGLE_API_KEY:
        print(f"\n❌ 오류: 선택한 {'유료' if is_paid else '무료'} API 키를 찾을 수 없거나 올바르지 않습니다.")
        print("'.env' 파일을 확인해 주세요.")
        return

    client = genai.Client(api_key=GOOGLE_API_KEY)

    print("\n[ AI 모델 선택 ]")
    if is_paid:
        print("1. gemini-3.1-pro (최신 유료 최상위 모델)")
        print("2. gemini-2.5-pro (안정화 유료 최상위 모델)")
        print("3. gemini-2.5-flash (무료/빠른 모델)")
        print("4. gemini-3-flash-preview (최신 지능)")
        print("5. gemini-3.5-flash (최신 모델)")
        print("6. 직접 모델명 입력")
        
        choice = input("👉 번호를 선택하세요 (1~6): ").strip()
        
        if choice == '1':
            selected_model = 'gemini-3.1-pro-preview'
        elif choice == '2':
            selected_model = 'gemini-2.5-pro'
        elif choice == '3':
            selected_model = 'gemini-2.5-flash'
        elif choice == '4':
            selected_model = 'gemini-3-flash-preview'
        elif choice == '5':
            selected_model = 'gemini-3.5-flash'
        elif choice == '6':
            selected_model = input("모델명을 입력하세요: ").strip()
        else:
            selected_model = 'gemini-3.1-pro-preview'
    else:
        print("1. gemini-2.5-flash (정식 버전, 가장 안정적)")
        print("2. gemini-3-flash-preview (최신 지능, 하루 20회)")
        print("3. gemini-3.5-flash (최신모델, 하루 20회)")
        print("4. 직접 모델명 입력")
        
        choice = input("👉 번호를 선택하세요 (1~4): ").strip()
        
        if choice == '1':
            selected_model = 'gemini-2.5-flash'
        elif choice == '2':
            selected_model = 'gemini-3-flash-preview'
        elif choice == '3':
            selected_model = 'gemini-3.5-flash'
        elif choice == '4':
            selected_model = input("모델명을 입력하세요: ").strip()
        else:
            selected_model = 'gemini-2.5-flash'

    print("\n[ 출제 범위 선택 ]")
    print("1. Part 1만 출제 (지문당 3문제 - 유형 a, b, c)")
    print("2. Part 2만 출제 (지문당 4문제 - 유형 d, e, f, g)")
    print("3. 전체 출제 (지문당 7문제 - Part 1 & 2 모두)")
    
    part_choice = input("👉 번호를 선택하세요 (1~3): ").strip()
    
    if part_choice == '1':
        q_per_passage = 3
        type_desc = "오직 'Part 1 (유형 a, b, c)'에 해당하는 3가지 유형의 문제만"
    elif part_choice == '2':
        q_per_passage = 4
        type_desc = "오직 'Part 2 (유형 d, e, f, g)'에 해당하는 4가지 유형의 문제만"
    else:
        q_per_passage = 7
        type_desc = "'Part 1과 Part 2'에 해당하는 전체 7가지 유형의 문제를 빠짐없이"

    try:
        with open("지침.md", "r", encoding="utf-8") as f:
            instruction = f.read()
        with open("지문파일.txt", "r", encoding="utf-8") as f:
            source_text = f.read()
    except FileNotFoundError:
        print("\n❌ 파일 로드 실패. 지침.md와 지문파일.txt를 확인하세요.")
        return

    # 원문의 시작 부분에도 분할 기준이 적용될 수 있도록 앞에 \n 추가
    text_to_split = "\n" + source_text.strip()
    # [지문 1], 지문 1, 1., 2., 1), 2) 등 다양한 지문 구분자를 인식하도록 정규식 개선
    passages = re.split(r'(?=\n\s*(?:\[?지문\s*\d+\]?|\d+[\.\)]\s+))', text_to_split)
    passages = [p.strip() for p in passages if p.strip()]
    
    chunk_size = 1 # AI가 한 번에 20개 이상의 문제를 만들다 누락하는 것을 방지하기 위해 1지문씩 출제
    chunks = [passages[i:i + chunk_size] for i in range(0, len(passages), chunk_size)]
    
    print(f"\n🚀 총 {len(passages)}개 지문을 {chunk_size}개씩, 총 {len(chunks)}세트로 나누어 진행합니다.")

    all_briefings = []
    all_problems = []
    all_answers = []
    
    global_q_number = 1 

    for idx, chunk in enumerate(chunks):
        print(f"\n▶️ [세트 {idx+1}/{len(chunks)}] 처리 중... (지문 {len(chunk)}개)")
        chunk_text = "\n\n".join(chunk)
        
        # 🚨 [지문 번호 계산] 이번 세트의 시작 지문 번호를 계산합니다 (1, 4, 7...)
        start_p_number = (idx * chunk_size) + 1
        
        expected_q_count = len(chunk) * q_per_passage
        end_q_number = global_q_number + expected_q_count - 1
        
        print(f"   - ✍️ 1차 문제 출제 중... (목표: {global_q_number}번 ~ {end_q_number}번, 지문 {start_p_number}번~)")
        current_usage = track_daily_usage(selected_model) 
        
        # 🚨 [1차 문제 출제] 해설지 양식 통일 지시 추가
        enhanced_prompt = (
            f"다음 {len(chunk)}개의 지문을 분석하여 지침에 명시된 문제 유형 중 **{type_desc}** 생성해 주세요.\n"
            f"🚨 절대 주의사항:\n"
            f"1. 각 지문당 지정된 유형으로 {q_per_passage}문제씩, 총 **{expected_q_count}문제**를 반드시 출력해야 합니다.\n"
            f"2. 문제 번호는 {global_q_number}번부터 {end_q_number}번까지 빠짐없이 순서대로 매기세요.\n"
            f"3. 🛑 [지문 번호 준수] 각 지문 위에 제목을 달 때, 반드시 **[지문 {start_p_number}]** 부터 시작해서 순차적으로 번호를 매기세요. (예: 이번 세트는 [지문 {start_p_number}], [지문 {start_p_number+1}]... 순서임)\n"
            f"4. [원문 누락 절대 금지] [지문 N] 제목 아래에 영어 원문 전체를 100% 그대로 출력하세요.\n"
            f"5. 🛑 [해설지 출력 양식 강제] 해설지 통일을 위해 임의로 표([정답표] 등)를 그리지 마세요. 모든 해설은 오직 'N. 정답: ◯ (간략한 핵심 이유)' 형태로만 통일하여 출력하세요.\n\n"
            f"{chunk_text}"
        )
        
        try:
            draft_result = call_gemini(enhanced_prompt, instruction, selected_model)
        except Exception as e:
            print(f"❌ 초안 오류 발생: {e}")
            print("⚠️ 작업을 즉시 중단합니다.")
            return

        print("   - 🔍 AI 검수위원의 논리 검토 중...")
        current_usage = track_daily_usage(selected_model) 
        
        # 🚨 [2차 검수] 수다 차단 + 앵무새 복붙 방지 및 해설지 통일
        review_instruction = (
            "당신은 고교 영어 검수위원장입니다. 초안의 오류를 수정하여 최종본만 출력하세요.\n"
            "🚨 절대 금지 및 출력 양식 강제 🚨\n"
            "1. 🛑 [수다 절대 금지 및 진짜 요약 작성] ===브리핑=== 파트에는 '검토하였습니다' 등의 인사말을 단 한 글자도 쓰지 마세요.\n"
            "   대신, 각 지문의 내용을 직접 읽고 파악하여 반드시 1~2줄의 '진짜 요약 문장'을 새로 작성하세요. (절대로 '[지문 N] 요약 내용'이라는 예시 글자를 그대로 앵무새처럼 복사해서 출력하지 마세요!)\n"
            f"2. [번호 및 수량 엄수] 문제 번호({global_q_number}~{end_q_number})와 지문 번호([지문 {start_p_number}]부터 시작)를 절대로 수정하거나 생략하지 마세요.\n"
            "3. [지문 사수] ===문제=== 파트에서 영어 원문을 절대로 지우지 마세요.\n"
            "4. 🛑 [해설지 양식 통일] ===해설=== 파트에는 [정답표]를 만들거나 지문 분석을 다시 적지 마세요. 무조건 아래 양식으로 번호 순서대로 나열만 하세요.\n"
            "   N. 정답: ◯ (핵심 이유 1~2줄)\n"
            "5. 오직 아래 3개의 구분자만 사용하세요.\n"
            "===브리핑===\n"
            "===문제===\n"
            "===해설==="
        )
        try:
            final_result = call_gemini(f"다음 초안을 검수하여 최종본을 출력하세요:\n\n{draft_result}", review_instruction, selected_model, is_review=True)
        except Exception as e:
            print(f"❌ 검수 중 오류 발생: {e}")
            print("⚠️ 작업을 즉시 중단합니다.")
            return

        parts = re.split(r'===브리핑===|===문제===|===해설===', final_result)
        
        if len(parts) >= 4:
            all_briefings.append(parts[1].strip())
            all_problems.append(parts[2].strip())
            all_answers.append(parts[3].strip())
        elif len(parts) == 3:
            all_briefings.append(parts[1].strip())
            all_problems.append(parts[2].strip())
        else:
            all_problems.append(final_result)
            
        global_q_number = end_q_number + 1

    print("\n✨ 모든 세트 완료. 폴더를 생성하고 파일을 조립합니다...")
    today_str = datetime.date.today().isoformat()
    folder_name = f"{today_str}-{exam_title}"
    
    if not os.path.exists(folder_name):
        os.makedirs(folder_name)
        print(f"📁 저장 폴더 생성: {folder_name}")
    
    final_problems_text = "\n\n".join(all_problems)
    final_briefings_text = "\n\n".join(all_briefings)
    final_answers_text = "\n\n".join(all_answers)

    problem_filename = os.path.join(folder_name, f"{exam_title}_문제.docx")
    explanation_filename = os.path.join(folder_name, f"{exam_title}_해설.docx")

    save_document(f"{exam_title} (문제지)", final_problems_text, problem_filename)
    
    full_explanation = f"■ 지문 핵심 분석\n\n{final_briefings_text}\n\n{'-'*50}\n\n[정답 및 상세 해설]\n\n{final_answers_text}"
    save_document(f"{exam_title} (해설 및 분석)", full_explanation, explanation_filename)
    
    print(f"\n🎉 작업 완료! '{folder_name}' 폴더를 확인해 보세요.")

if __name__ == "__main__":
    main()