import time
import math
import os
import sys

if sys.platform == 'win32':
    sys.stdout.reconfigure(encoding='utf-8')

# ANSI color codes
BLUE_BG   = '\033[44m'  # second hand - blue background
PURPLE_BG = '\033[45m'  # minute hand - purple background
GREEN_BG  = '\033[42m'  # hour hand   - green background
RED_FG    = '\033[31m'  # numeral III - red text
RESET     = '\033[0m'

WIDTH = 79
HEIGHT = 37
CX = WIDTH // 2
CY = HEIGHT // 2
RX = 36
RY = 17

ROMAN = {
    1: 'I', 2: 'II', 3: 'III', 4: 'IV',
    5: 'V', 6: 'VI', 7: 'VII', 8: 'VIII',
    9: 'IX', 10: 'X', 11: 'XI', 12: 'XII'
}

def make_canvas():
    return [[(' ', '') for _ in range(WIDTH)] for _ in range(HEIGHT)]

def plot(canvas, x, y, ch, color=''):
    xi = int(round(x))
    yi = int(round(y))
    if 0 <= xi < WIDTH and 0 <= yi < HEIGHT:
        canvas[yi][xi] = (ch, color)

def plot_str(canvas, x, y, s, color=''):
    xi = int(round(x)) - len(s) // 2
    yi = int(round(y))
    for i, ch in enumerate(s):
        if 0 <= xi + i < WIDTH and 0 <= yi < HEIGHT:
            canvas[yi][xi + i] = (ch, color)

def draw_line(canvas, angle_deg, lx, ly, ch, color, steps=30):
    rad = math.radians(angle_deg - 90)
    for i in range(1, steps + 1):
        t = i / steps
        plot(canvas,
             CX + lx * t * math.cos(rad),
             CY + ly * t * math.sin(rad),
             ch, color)

def render_canvas(canvas):
    lines = []
    for row in canvas:
        line = ''
        for ch, color in row:
            if color:
                line += color + ch + RESET
            else:
                line += ch
        lines.append(line)
    return lines

def draw_clock():
    now  = time.localtime()
    sec  = now.tm_sec
    min_ = now.tm_min  + sec  / 60
    hour = (now.tm_hour % 12) + min_ / 60

    canvas = make_canvas()

    # Outer circle
    for deg in range(360):
        rad = math.radians(deg)
        plot(canvas, CX + RX * math.cos(rad), CY + RY * math.sin(rad), '*')

    # Roman numerals + tick marks
    for h in range(1, 13):
        angle = math.radians(h * 30 - 90)
        for r in (RX - 1, RX - 2):
            plot(canvas, CX + r * math.cos(angle), CY + (r / RX) * RY * math.sin(angle), '|')
        nx = CX + (RX - 5) * math.cos(angle)
        ny = CY + (RY - 3) * math.sin(angle)
        color = RED_FG if h == 3 else ''
        plot_str(canvas, nx, ny, ROMAN[h], color)

    # Hands (order matters: later = on top)
    draw_line(canvas, hour * 30, RX * 0.45, RY * 0.45, 'H', GREEN_BG,  20)
    draw_line(canvas, min_ * 6,  RX * 0.70, RY * 0.70, 'M', PURPLE_BG, 28)
    draw_line(canvas, sec  * 6,  RX * 0.88, RY * 0.88, '+', BLUE_BG,   34)
    plot(canvas, CX, CY, 'O')

    lines = render_canvas(canvas)

    time_str  = time.strftime('%H:%M:%S', now)
    date_str  = time.strftime('%d/%m/%Y', now)
    days      = ['Monday','Tuesday','Wednesday','Thursday','Friday','Saturday','Sunday']
    day_name  = days[now.tm_wday]

    pad       = lambda s: ' ' * ((WIDTH - len(s)) // 2) + s
    header    = pad('=== ANALOG CLOCK ===')
    time_line = pad(time_str)
    date_line = pad(day_name + '  ' + date_str)
    sep       = pad('-' * 30)
    legend    = (GREEN_BG  + 'H' + RESET + '=hour   ' +
                 PURPLE_BG + 'M' + RESET + '=minute   ' +
                 BLUE_BG   + '+' + RESET + '=second')
    stop      = '  Press Ctrl+C to stop'

    return '\n'.join([header] + lines + [time_line, date_line, sep, '  ' + legend, stop])

def main():
    os.system('cls' if os.name == 'nt' else 'clear')
    if os.name == 'nt':
        os.system('')   # enable ANSI colors in PowerShell
    try:
        first = True
        while True:
            frame = draw_clock()
            if first:
                print(frame, flush=True)
                first = False
            else:
                print('\033[H' + frame, flush=True)
            time.sleep(1)
    except KeyboardInterrupt:
        print('\n\nClock stopped.')

if __name__ == '__main__':
    main()