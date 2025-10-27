import pandas as pd
import random
import os

def clear_screen():
    """터미널 화면을 깨끗하게 지웁니다."""
    # Windows에서는 'cls', Mac/Linux에서는 'clear'
    os.system('cls' if os.name == 'nt' else 'clear')

def load_words_from_excel(filename="MyVocab.xlsx", sheet_name=None):
    """로컬 Excel 파일에서 단어 목록을 불러옵니다."""
    try:
        # Sheet 선택 기능 추가
        if sheet_name:
            df = pd.read_excel(filename, sheet_name=sheet_name)
        else:
            df = pd.read_excel(filename)

        df.fillna('', inplace=True)
        word_list = df.to_dict('records')
        
        if not word_list or 'Word' not in word_list[0] or 'Meaning' not in word_list[0]:
             print("❌ Excel 파일에 'Word' 또는 'Meaning' 열이 없습니다. 열 이름을 확인해주세요.")
             return None

        print(f"✅ 단어 DB 연결 성공! ({len(word_list)}개 단어 로드 완료)")
        return word_list
    except FileNotFoundError:
        print(f"❌ '{filename}' 파일을 찾을 수 없습니다. 파이썬 파일과 같은 폴더에 있는지 확인해주세요.")
        return None
    except ValueError as e:
        print(f"❌ 잘못된 Sheet 이름입니다: {e}")
        return None
    except Exception as e:
        print(f"❌ 파일을 읽는 중 오류가 발생했습니다: {e}")
        return None

def debug_show_loaded_words(word_list):
    """로드된 단어 정보를 표 형태로 출력합니다 (디버깅용)."""
    if not word_list:
        print("❌ 로드된 단어가 없습니다.")
        return

    from tabulate import tabulate

    # 단어 데이터를 표 형태로 변환
    table_data = [
        [i + 1, word['Word'], word['Meaning'], word.get('Synonyms', '없음'), word.get('Antonyms', '없음')]
        for i, word in enumerate(word_list)
    ]

    headers = ["번호", "단어", "뜻", "동의어", "반의어"]
    print("\n--- 로드된 단어 목록 ---")
    print(tabulate(table_data, headers=headers, tablefmt="grid"))
    print("-------------------------\n")

# --- 각 퀴즈 유형별 문제 생성 함수 ---

def get_quiz_meaning(correct_word, all_words):
    """퀴즈 유형 1: 단어 보고 뜻 맞추기 (객관식)"""
    question = f"다음 단어의 뜻은 무엇일까요?\n▶️.  {correct_word['Word']}"
    
    # 정답을 제외한 나머지 단어들 중에서 오답 보기 3개 추출
    wrong_words = [word for word in all_words if word['Word'] != correct_word['Word']]
    wrong_options = random.sample(wrong_words, 3)
    
    options = [word['Meaning'] for word in wrong_options]
    options.append(correct_word['Meaning'])
    random.shuffle(options)
    
    # 보기 텍스트 만들기
    options_text = "\n".join([f"  {i+1}. {opt}" for i, opt in enumerate(options)])
    
    # 정답이 몇 번인지 찾기
    correct_choice_index = str(options.index(correct_word['Meaning']) + 1)
    
    return f"{question}\n\n{options_text}", correct_choice_index

def get_quiz_word(correct_word, all_words):
    """퀴즈 유형 2: 뜻 보고 단어 맞추기 (객관식)"""
    question = f"다음 뜻을 가진 영어 단어는 무엇일까요?\n▶️.  {correct_word['Meaning']}"
    
    wrong_words = [word for word in all_words if word['Word'] != correct_word['Word']]
    wrong_options = random.sample(wrong_words, 3)
    
    options = [word['Word'] for word in wrong_options]
    options.append(correct_word['Word'])
    random.shuffle(options)
    
    options_text = "\n".join([f"  {i+1}. {opt}" for i, opt in enumerate(options)])
    correct_choice_index = str(options.index(correct_word['Word']) + 1)
    
    return f"{question}\n\n{options_text}", correct_choice_index

def get_quiz_spelling(correct_word, all_words):
    """퀴즈 유형 3: 뜻 보고 단어 쓰기 (주관식)"""
    question = f"다음 뜻을 가진 영어 단어를 입력하세요.\n▶️.  {correct_word['Meaning']}"
    answer = correct_word['Word']
    return question, answer

def get_quiz_synonym(correct_word, all_words):
    """퀴즈 유형 4: 동의어 맞추기 (객관식)"""
    question = f"단어 '{correct_word['Word']}'의 동의어는 무엇일까요?"

    # 정답 동의어를 쉼표로 구분하여 리스트로 변환
    correct_synonyms = [s.strip() for s in str(correct_word['Synonyms']).split(',')]
    correct_synonym = correct_synonyms[0] if correct_synonyms else None

    if not correct_synonym:
        return "동의어 데이터가 부족합니다.", None

    # 정답을 제외한 나머지 단어들 중에서 오답 보기 3개 추출
    wrong_words = [word for word in all_words if word['Word'] != correct_word['Word']]
    wrong_options = random.sample(wrong_words, 3)

    options = [word['Word'] for word in wrong_options]
    options.append(correct_synonym)
    random.shuffle(options)

    # 보기 텍스트 만들기
    options_text = "\n".join([f"  {i+1}. {opt}" for i, opt in enumerate(options)])

    # 정답이 몇 번인지 찾기
    correct_choice_index = str(options.index(correct_synonym) + 1)

    return f"{question}\n\n{options_text}", correct_choice_index

def get_quiz_antonym(correct_word, all_words):
    """퀴즈 유형 5: 반의어 맞추기 (객관식)"""
    question = f"단어 '{correct_word['Word']}'의 반의어는 무엇일까요?"

    # 정답 반의어를 쉼표로 구분하여 리스트로 변환
    correct_antonyms = [a.strip() for a in str(correct_word['Antonyms']).split(',')]
    correct_antonym = correct_antonyms[0] if correct_antonyms else None

    if not correct_antonym:
        return "반의어 데이터가 부족합니다.", None

    # 정답을 제외한 나머지 단어들 중에서 오답 보기 3개 추출
    wrong_words = [word for word in all_words if word['Word'] != correct_word['Word']]
    wrong_options = random.sample(wrong_words, 3)

    options = [word['Word'] for word in wrong_options]
    options.append(correct_antonym)
    random.shuffle(options)

    # 보기 텍스트 만들기
    options_text = "\n".join([f"  {i+1}. {opt}" for i, opt in enumerate(options)])

    # 정답이 몇 번인지 찾기
    correct_choice_index = str(options.index(correct_antonym) + 1)

    return f"{question}\n\n{options_text}", correct_choice_index

def main():
    """메인 퀴즈 프로그램 실행 함수"""
    # Sheet 선택
    print("--- 사용 가능한 Sheet 목록 ---")
    print("Day01, Day02, Day03 등과 같은 Sheet 이름을 입력하세요.")
    sheet_name = input("불러올 Sheet 이름을 입력하세요: ").strip()

    word_list = load_words_from_excel(sheet_name=sheet_name)
    if not word_list:
        return

    # --- 퀴즈 시작 전, 퀴즈 유형 선택 ---
    quiz_functions = {
        '1': get_quiz_meaning,
        '2': get_quiz_word,
        '3': get_quiz_spelling,
        '4': get_quiz_synonym,
        '5': get_quiz_antonym
    }

    quiz_type = ''
    while quiz_type not in quiz_functions:
        clear_screen()
        
        # debug_show_loaded_words(word_list)  # 디버깅용 함수 호출
        
        print("------------------ 퀴즈 유형 선택 ------------------")
        print("1. 단어 보고 뜻 맞추기 (객관식)")
        print("2. 뜻 보고 단어 맞추기 (객관식)")
        print("3. 뜻 보고 철자 쓰기 (주관식)")
        print("4. 동의어 맞추기 (주관식)")
        print("5. 반의어 맞추기 (객관식)")
        print("--------------------------------------------------")
        quiz_type = input("원하는 퀴즈의 번호를 입력하세요: ").strip()

        # 동의어 퀴즈를 선택했는데 동의어 데이터가 부족한 경우 예외 처리
        if quiz_type == '4':
            synonym_words = [word for word in word_list if word['Synonyms']]
            if len(synonym_words) < 1:
                print("\n⚠️ 퀴즈를 진행할 동의어 데이터가 부족합니다. 다른 유형을 선택해주세요.")
                input("계속하려면 Enter를 누르세요...")
                quiz_type = '' # 선택 초기화

    selected_quiz_func = quiz_functions[quiz_type]
    
    # 출제할 단어 목록 준비 (동의어 퀴즈는 동의어가 있는 단어만)
    if quiz_type == '4':
        quiz_word_list = [word for word in word_list if word['Synonyms']]
    else:
        quiz_word_list = word_list.copy()
        
    random.shuffle(quiz_word_list) # 단어 목록을 랜덤으로 섞음
    
    total_quizzes = len(quiz_word_list)
    score = 0
    
    clear_screen()
    print(f"\n🚀 총 {total_quizzes}개의 단어 퀴즈를 시작합니다! 🚀")
    input("준비가 되었으면 Enter를 눌러주세요...") # 사용자가 시작할 준비를 할 시간

    for i, current_word in enumerate(quiz_word_list):
        clear_screen()
        print(f"--- 문제 {i+1}/{total_quizzes} ---")
        
        # 선택된 유형의 문제와 정답 생성
        question, answer = selected_quiz_func(current_word, word_list)
        
        print(f"\n{question}\n") # 생성된 문제를 화면에 출력
        
        user_input = input("정답을 입력하세요: ").strip().lower()
        
        is_synonym_quiz = isinstance(answer, list)
        correct = False
        
        if is_synonym_quiz:
            if user_input in answer:
                correct = True
        else:
            if user_input == str(answer).lower():
                correct = True
        
        if correct:
            score += 1
            print("\n🎉 정답입니다!")
            if is_synonym_quiz and len(answer) > 1:
                print(f"(다른 동의어: {', '.join(answer)})")
        else:
            correct_answer_display = ', '.join(answer) if is_synonym_quiz else answer
            print(f"\n❌ 오답입니다. 정답: '{correct_answer_display}'")
            
        input("\n다음 문제로 넘어가려면 Enter를 누르세요...")

    clear_screen()
    print("\n\n--- 퀴즈 종료 ---")
    print(f"총 {total_quizzes}문제 중 {score}문제를 맞혔습니다!")
    print(f"점수: {score/total_quizzes*100:.1f}점")

if __name__ == "__main__":
    main()
