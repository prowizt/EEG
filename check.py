import urllib.request
import json

# 여기에 선생님의 API 키를 넣어주세요.
API_KEY = "AIzaSyDJqNbqqhJQIG5z6_8wQZBCFrOUH0euc0I"
url = f"https://generativelanguage.googleapis.com/v1beta/models?key={API_KEY}"

print("구글 서버에서 사용 가능한 모델 목록을 가져오는 중입니다...\n")

try:
    req = urllib.request.Request(url)
    with urllib.request.urlopen(req) as response:
        data = json.loads(response.read().decode())
        
        print("✅ 선생님의 API 키로 사용할 수 있는 모델 이름 목록:")
        print("-" * 50)
        for model in data.get('models', []):
            # 텍스트 생성이 가능한 모델만 필터링해서 출력
            if 'generateContent' in model.get('supportedGenerationMethods', []):
                # 'models/' 글자를 빼고 핵심 이름만 출력
                clean_name = model.get('name').replace('models/', '')
                print(clean_name)
        print("-" * 50)
        
except Exception as e:
    print(f"❌ 목록을 가져오는 중 오류가 발생했습니다: {e}")