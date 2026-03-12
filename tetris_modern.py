import sys
import random
from dataclasses import dataclass

import pygame


# -----------------------
# 기본 설정
# -----------------------

GRID_WIDTH = 10
GRID_HEIGHT = 20
CELL_SIZE = 32

SIDE_PANEL_WIDTH = 200
WINDOW_WIDTH = GRID_WIDTH * CELL_SIZE + SIDE_PANEL_WIDTH
WINDOW_HEIGHT = GRID_HEIGHT * CELL_SIZE

FPS = 60
DROP_INTERVAL_START = 800  # ms
DROP_INTERVAL_MIN = 150
DROP_INTERVAL_STEP = 40


# -----------------------
# 색상 팔레트 (요즘 감성)
# -----------------------

BG_COLOR = (15, 15, 20)
GRID_COLOR = (40, 40, 60)
TEXT_COLOR = (230, 230, 240)
GHOST_COLOR = (80, 90, 120)

BLOCK_COLORS = [
    (0, 230, 255),   # I - 네온 시안
    (255, 180, 0),   # L - 오렌지
    (0, 200, 120),   # S - 민트
    (255, 70, 120),  # Z - 핑크
    (160, 120, 255), # T - 보라
    (255, 220, 70),  # O - 옐로우
    (120, 210, 255), # J - 스카이
]


# -----------------------
# 테트리스 블럭 정의
# -----------------------

SHAPES = [
    # I
    [[1, 1, 1, 1]],
    # L
    [[1, 0, 0],
     [1, 1, 1]],
    # S
    [[0, 1, 1],
     [1, 1, 0]],
    # Z
    [[1, 1, 0],
     [0, 1, 1]],
    # T
    [[0, 1, 0],
     [1, 1, 1]],
    # O
    [[1, 1],
     [1, 1]],
    # J
    [[0, 0, 1],
     [1, 1, 1]],
]


def rotate(shape):
    return [list(row) for row in zip(*shape[::-1])]


@dataclass
class Piece:
    shape: list
    x: int
    y: int
    color: tuple


@dataclass
class Particle:
    x: float
    y: float
    vx: float
    vy: float
    life: float
    color: tuple


class TetrisGame:
    def __init__(self):
        pygame.init()
        pygame.display.set_caption("Modern Tetris - Brain Reset")
        self.screen = pygame.display.set_mode((WINDOW_WIDTH, WINDOW_HEIGHT))
        self.clock = pygame.time.Clock()

        self.font_small = pygame.font.SysFont("malgungothic", 16)
        self.font_medium = pygame.font.SysFont("malgungothic", 20, bold=True)
        self.font_big = pygame.font.SysFont("malgungothic", 32, bold=True)

        self.grid = [[None for _ in range(GRID_WIDTH)] for _ in range(GRID_HEIGHT)]
        self.current_piece = self.new_piece()
        self.next_piece = self.new_piece()

        self.drop_timer = 0
        self.drop_interval = DROP_INTERVAL_START

        self.score = 0
        self.level = 1
        self.lines_cleared = 0
        self.game_over = False

        self.particles: list[Particle] = []

    # -----------------------
    # 게임 로직
    # -----------------------

    def new_piece(self) -> Piece:
        idx = random.randrange(len(SHAPES))
        shape = SHAPES[idx]
        color = BLOCK_COLORS[idx]
        x = GRID_WIDTH // 2 - len(shape[0]) // 2
        y = 0
        return Piece(shape, x, y, color)

    def collides(self, shape, x, y) -> bool:
        for j, row in enumerate(shape):
            for i, cell in enumerate(row):
                if not cell:
                    continue
                gx = x + i
                gy = y + j
                if gx < 0 or gx >= GRID_WIDTH or gy >= GRID_HEIGHT:
                    return True
                if gy >= 0 and self.grid[gy][gx] is not None:
                    return True
        return False

    def lock_piece(self):
        p = self.current_piece
        for j, row in enumerate(p.shape):
            for i, cell in enumerate(row):
                if not cell:
                    continue
                gx = p.x + i
                gy = p.y + j
                if 0 <= gy < GRID_HEIGHT and 0 <= gx < GRID_WIDTH:
                    self.grid[gy][gx] = p.color

        cleared_lines = self.clear_lines()
        self.update_score_and_level(cleared_lines)

        self.current_piece = self.next_piece
        self.next_piece = self.new_piece()

        if self.collides(self.current_piece.shape, self.current_piece.x, self.current_piece.y):
            self.game_over = True

    def clear_lines(self) -> int:
        full_rows = [y for y in range(GRID_HEIGHT) if all(self.grid[y][x] is not None for x in range(GRID_WIDTH))]

        if not full_rows:
            return 0

        # 파티클 효과 생성
        for y in full_rows:
            for x in range(GRID_WIDTH):
                color = self.grid[y][x] or random.choice(BLOCK_COLORS)
                cx = x * CELL_SIZE + CELL_SIZE / 2
                cy = y * CELL_SIZE + CELL_SIZE / 2
                for _ in range(6):
                    angle_vx = random.uniform(-2.0, 2.0)
                    angle_vy = random.uniform(-4.0, -1.0)
                    life = random.uniform(0.5, 1.0)
                    self.particles.append(Particle(cx, cy, angle_vx, angle_vy, life, color))

        # 실제 라인 제거
        for y in reversed(full_rows):
            del self.grid[y]
            self.grid.insert(0, [None for _ in range(GRID_WIDTH)])

        return len(full_rows)

    def update_score_and_level(self, cleared: int):
        if cleared <= 0:
            return
        base = {1: 100, 2: 250, 3: 450, 4: 800}.get(cleared, 1000)
        self.score += base * self.level
        self.lines_cleared += cleared

        new_level = 1 + self.lines_cleared // 10
        if new_level != self.level:
            self.level = new_level
            self.drop_interval = max(DROP_INTERVAL_MIN, DROP_INTERVAL_START - (self.level - 1) * DROP_INTERVAL_STEP)

    def hard_drop(self):
        while not self.collides(self.current_piece.shape, self.current_piece.x, self.current_piece.y + 1):
            self.current_piece.y += 1
        self.lock_piece()

    def move(self, dx: int):
        p = self.current_piece
        if not self.collides(p.shape, p.x + dx, p.y):
            p.x += dx

    def soft_drop(self):
        p = self.current_piece
        if not self.collides(p.shape, p.x, p.y + 1):
            p.y += 1
        else:
            self.lock_piece()

    def rotate_piece(self):
        p = self.current_piece
        new_shape = rotate(p.shape)
        # 간단한 벽킥
        for offset in (0, -1, 1, -2, 2):
            new_x = p.x + offset
            if not self.collides(new_shape, new_x, p.y):
                p.shape = new_shape
                p.x = new_x
                return

    def ghost_position(self):
        p = self.current_piece
        y = p.y
        while not self.collides(p.shape, p.x, y + 1):
            y += 1
        return y

    # -----------------------
    # 파티클 업데이트
    # -----------------------

    def update_particles(self, dt):
        alive = []
        for part in self.particles:
            part.life -= dt
            if part.life <= 0:
                continue
            part.x += part.vx
            part.y += part.vy
            part.vy += 15 * dt  # 중력 느낌
            alive.append(part)
        self.particles = alive

    # -----------------------
    # 렌더링
    # -----------------------

    def draw_block(self, x, y, color, surface=None, alpha=None):
        if surface is None:
            surface = self.screen
        rect = pygame.Rect(x, y, CELL_SIZE, CELL_SIZE)

        # 베이스 사각형 (살짝 어두운 톤)
        base_color = tuple(int(c * 0.7) for c in color)
        pygame.draw.rect(surface, base_color, rect)

        # 그라데이션 느낌의 상단 하이라이트
        highlight = pygame.Surface((CELL_SIZE, CELL_SIZE // 2), pygame.SRCALPHA)
        h_color = (*color, 180)
        highlight.fill(h_color)
        surface.blit(highlight, (x, y))

        # 아웃라인
        pygame.draw.rect(surface, (10, 10, 20), rect, 1)

    def draw_grid(self):
        # 배경
        self.screen.fill(BG_COLOR)

        # 그리드 라인
        for x in range(GRID_WIDTH + 1):
            px = x * CELL_SIZE
            pygame.draw.line(self.screen, GRID_COLOR, (px, 0), (px, WINDOW_HEIGHT))
        for y in range(GRID_HEIGHT + 1):
            py = y * CELL_SIZE
            pygame.draw.line(self.screen, GRID_COLOR, (0, py), (GRID_WIDTH * CELL_SIZE, py))

        # 고정된 블럭
        for y in range(GRID_HEIGHT):
            for x in range(GRID_WIDTH):
                color = self.grid[y][x]
                if color:
                    self.draw_block(x * CELL_SIZE, y * CELL_SIZE, color)

        # 고스트 블럭
        gy = self.ghost_position()
        p = self.current_piece
        ghost_surface = pygame.Surface((GRID_WIDTH * CELL_SIZE, GRID_HEIGHT * CELL_SIZE), pygame.SRCALPHA)
        ghost_color = GHOST_COLOR
        for j, row in enumerate(p.shape):
            for i, cell in enumerate(row):
                if not cell:
                    continue
                gx = p.x + i
                gy_cell = gy + j
                if gy_cell < 0:
                    continue
                x_pix = gx * CELL_SIZE
                y_pix = gy_cell * CELL_SIZE
                rect = pygame.Rect(x_pix, y_pix, CELL_SIZE, CELL_SIZE)
                pygame.draw.rect(ghost_surface, (*ghost_color, 100), rect, border_radius=4)
        self.screen.blit(ghost_surface, (0, 0))

        # 현재 조각
        for j, row in enumerate(p.shape):
            for i, cell in enumerate(row):
                if not cell:
                    continue
                gx = p.x + i
                gy_cell = p.y + j
                if gy_cell < 0:
                    continue
                self.draw_block(gx * CELL_SIZE, gy_cell * CELL_SIZE, p.color)

        # 파티클
        for part in self.particles:
            alpha = max(0, min(255, int(255 * (part.life / 1.0))))
            color = (*part.color, alpha)
            pygame.draw.circle(self.screen, color, (int(part.x), int(part.y)), 4)

        # 사이드 패널
        self.draw_side_panel()

    def draw_side_panel(self):
        x0 = GRID_WIDTH * CELL_SIZE
        panel_rect = pygame.Rect(x0, 0, SIDE_PANEL_WIDTH, WINDOW_HEIGHT)
        pygame.draw.rect(self.screen, (20, 20, 30), panel_rect)

        title = self.font_big.render("BRAIN RESET", True, TEXT_COLOR)
        self.screen.blit(title, (x0 + 20, 20))

        sub = self.font_small.render("Modern Tetris", True, (160, 160, 190))
        self.screen.blit(sub, (x0 + 22, 60))

        # Score / Level
        y = 110
        for label, value in [("SCORE", self.score), ("LEVEL", self.level), ("LINES", self.lines_cleared)]:
            text_label = self.font_small.render(label, True, (150, 150, 180))
            text_value = self.font_medium.render(str(value), True, TEXT_COLOR)
            self.screen.blit(text_label, (x0 + 20, y))
            self.screen.blit(text_value, (x0 + 20, y + 20))
            y += 60

        # Next piece
        next_label = self.font_small.render("NEXT", True, (150, 150, 180))
        self.screen.blit(next_label, (x0 + 20, y))
        y += 25

        box_rect = pygame.Rect(x0 + 20, y, 120, 120)
        pygame.draw.rect(self.screen, (25, 25, 40), box_rect, border_radius=10)
        pygame.draw.rect(self.screen, (60, 60, 90), box_rect, 2, border_radius=10)

        np = self.next_piece
        shape = np.shape
        w = len(shape[0]) * CELL_SIZE
        h = len(shape) * CELL_SIZE
        offset_x = x0 + 20 + (120 - w) // 2
        offset_y = y + (120 - h) // 2
        for j, row in enumerate(shape):
            for i, cell in enumerate(row):
                if not cell:
                    continue
                bx = offset_x + i * CELL_SIZE
                by = offset_y + j * CELL_SIZE
                self.draw_block(bx, by, np.color)

        # 컨트롤 안내
        help_y = y + 140
        help_texts = [
            "← → : 이동",
            "↑ : 회전",
            "↓ : 천천히 내리기",
            "Space : 하드드롭",
            "Esc : 일시정지 / 종료",
        ]
        for line in help_texts:
            t = self.font_small.render(line, True, (150, 150, 180))
            self.screen.blit(t, (x0 + 20, help_y))
            help_y += 18

    def draw_game_over(self):
        overlay = pygame.Surface((WINDOW_WIDTH, WINDOW_HEIGHT), pygame.SRCALPHA)
        overlay.fill((0, 0, 0, 180))
        self.screen.blit(overlay, (0, 0))

        text1 = self.font_big.render("GAME OVER", True, (255, 120, 140))
        text2 = self.font_medium.render("Press R to Restart, Esc to Quit", True, TEXT_COLOR)
        self.screen.blit(text1, (WINDOW_WIDTH // 2 - text1.get_width() // 2, WINDOW_HEIGHT // 2 - 40))
        self.screen.blit(text2, (WINDOW_WIDTH // 2 - text2.get_width() // 2, WINDOW_HEIGHT // 2 + 10))

    # -----------------------
    # 메인 루프
    # -----------------------

    def run(self):
        running = True
        paused = False
        last_tick = pygame.time.get_ticks()

        while running:
            dt = self.clock.tick(FPS) / 1000.0
            self.update_particles(dt)

            for event in pygame.event.get():
                if event.type == pygame.QUIT:
                    running = False
                elif event.type == pygame.KEYDOWN:
                    if event.key == pygame.K_ESCAPE:
                        if self.game_over:
                            running = False
                        else:
                            paused = not paused
                    if not paused and not self.game_over:
                        if event.key == pygame.K_LEFT:
                            self.move(-1)
                        elif event.key == pygame.K_RIGHT:
                            self.move(1)
                        elif event.key == pygame.K_UP:
                            self.rotate_piece()
                        elif event.key == pygame.K_DOWN:
                            self.soft_drop()
                        elif event.key == pygame.K_SPACE:
                            self.hard_drop()
                    if self.game_over:
                        if event.key == pygame.K_r:
                            self.__init__()  # 간단 리셋

            if not paused and not self.game_over:
                now = pygame.time.get_ticks()
                self.drop_timer += now - last_tick
                if self.drop_timer >= self.drop_interval:
                    self.drop_timer = 0
                    self.soft_drop()
                last_tick = now
            else:
                last_tick = pygame.time.get_ticks()

            self.draw_grid()
            if self.game_over:
                self.draw_game_over()

            pygame.display.flip()

        pygame.quit()
        sys.exit(0)


if __name__ == "__main__":
    try:
        game = TetrisGame()
        game.run()
    except Exception as e:
        print("에러 발생:", e)
        pygame.quit()
        sys.exit(1)

