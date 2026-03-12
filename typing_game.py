import random
import time
import os
import sys


RANDOM_SYLLABLES = [
    "가", "나", "다", "라", "마", "바", "사", "아", "자", "차", "카", "타", "파", "하",
    "가나", "라마", "바사", "아자", "차카", "타파", "하하", "호호", "ㅋㅋ", "ㅎㅎ",
]

RANDOM_WORDS = [
    "멍해", "두뇌회전", "집중력", "커피", "휴식", "리셋", "아이디어", "로스터엔진",
    "타자연습", "창의력", "마음비우기", "느긋하게", "천천히", "몰입",
]

RANDOM_SENTENCES = [
    "생각은 잠시 멈추고 손가락만 움직여 봅시다.",
    "틀려도 괜찮아요. 그냥 두드려요.",
    "완벽함보다 흐름이 더 중요해요.",
    "스크린을 보지 말고 리듬만 느껴 보세요.",
    "지금 이 순간에만 집중해 봅시다.",
]


def clear_screen():
    if os.name == "nt":
        os.system("cls")
    else:
        os.system("clear")


def pick_prompt(mode: str) -> str:
    if mode == "1":
        length = random.randint(3, 8)
        return "".join(random.choice(RANDOM_SYLLABLES) for _ in range(length))
    elif mode == "2":
        length = random.randint(2, 5)
        return " ".join(random.choice(RANDOM_WORDS) for _ in range(length))
    elif mode == "3":
        return random.choice(RANDOM_SENTENCES)
    else:
        return "모드 오류"


def print_intro():
    clear_screen()
    print("====================================")
    print("      두뇌 리셋 한글 타이핑 게임      ")
    print("====================================")
    print()
    print("머리가 멍~할 때, 그냥 막 치면서 두뇌를 풀어주는 작은 게임입니다.")
    print()
    print("규칙:")
    print("- 화면에 나오는 글자를 그대로 입력하고 Enter를 누르세요.")
    print("- 정확할수록 점수가 올라가고, 연속 성공 시 콤보가 쌓입니다.")
    print("- 완벽히 안 맞아도 괜찮아요. 그냥 손가락을 계속 움직여 주세요.")
    print()
    print("종료하고 싶을 때는 'quit' 또는 'q'를 입력하세요.")
    print()
    input("시작하려면 Enter를 누르세요...")


def choose_mode():
    clear_screen()
    print("===== 모드 선택 =====")
    print("1) 랜덤 한글 음절 (두드리기 느낌)")
    print("2) 랜덤 단어 묶음 (조금 더 의미 있음)")
    print("3) 짧은 문장 (집중해서 따라치기)")
    print()
    mode = ""
    while mode not in ("1", "2", "3"):
        mode = input("원하는 모드 번호를 입력하세요 (1/2/3): ").strip()
    return mode


def game_loop():
    print_intro()
    mode = choose_mode()
    clear_screen()

    score = 0
    combo = 0
    round_count = 0
    start_time = time.time()

    while True:
        round_count += 1
        target = pick_prompt(mode)

        clear_screen()
        elapsed = int(time.time() - start_time)
        print("===== 두뇌 리셋 타이핑 =====")
        print(f"라운드: {round_count}")
        print(f"점수: {score}   콤보: {combo}")
        print(f"경과 시간: {elapsed}초")
        print("--------------------------")
        print("아래 텍스트를 그대로 입력해 주세요.")
        print("(그냥 아무 말이나 쳐보고 싶으면 마음대로 변형해도 됩니다.)")
        print()
        print("目 타이핑할 문장 目")
        print(target)
        print()

        user = input("입력 (종료: q 또는 quit): ")

        if user.lower() in ("q", "quit"):
            break

        if user == target:
            base = 10
            combo += 1
            bonus = combo * 2
            gained = base + bonus
            score += gained
            feedback = f"정확히 입력! +{gained}점 (콤보 {combo}!)"
        else:
            same = 0
            min_len = min(len(user), len(target))
            for i in range(min_len):
                if user[i] == target[i]:
                    same += 1
            similarity = same / max(len(target), 1)
            gained = int(10 * similarity)
            if gained > 0:
                combo += 1
                score += gained
                feedback = f"비슷하게 쳤어요! +{gained}점 (콤보 {combo})"
            else:
                combo = 0
                feedback = "완전 엉망이지만 괜찮아요. 손을 계속 움직여요 :)"

        print()
        print(feedback)
        print()
        input("다음 라운드로 가려면 Enter...")

    clear_screen()
    total_time = int(time.time() - start_time)
    print("===== 세션 종료 =====")
    print(f"총 라운드: {round_count - 1}")
    print(f"최종 점수: {score}")
    print(f"플레이 시간: {total_time}초")
    print()
    print("머리 정리에 조금이나마 도움이 되었기를 바랍니다.")
    print("다시 하고 싶으면 프로그램을 다시 실행해 주세요.")
    print()


if __name__ == "__main__":
    try:
        game_loop()
    except KeyboardInterrupt:
        print("\n게임을 종료합니다. 수고하셨어요!")
        sys.exit(0)

