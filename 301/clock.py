import time
import math
import os
import sys

WIDTH = 60
HEIGHT = 30
CX = WIDTH // 2
CY = HEIGHT // 2
RX = 26
RY = 12

def draw_clock():
    now = time.localtime()
    sec = now.tm_sec
    min_ = now.tm_min + sec / 60
    hour = (now.tm_hour % 12) + min_ / 60

    canvas = [[' ' for _ in range(WIDTH)] for _ in range(HEIGHT)]

    def plot(x, y, ch):
        xi = int(round(x))
        yi = int(round(y))
        if 0 <= xi < WIDTH and 0 <= yi < HEIGHT:
            canvas[yi][xi] = ch

    # Draw clock circle
    for deg in range(0, 360, 2):
        rad = math.radians(deg)
        x = CX + RX * math.cos(rad)
        y = CY + RY * math.sin(rad)
        plot(x, y, '*')

    # Draw hour markers (12 numbers)
    for h in range(1, 13):
        angle = math.radians(h * 30 - 90)
        x = CX + (RX - 2) * math.cos(angle)
        y = CY + (RY - 1) * math.sin(angle)
        plot(x, y, str(h % 10))

    # Draw hour hand (short)
    hour_angle = math.radians(hour * 30 - 90)
    for i in range(1, 9):
        t = i / 10
        x = CX + (RX * 0.45) * t * math.cos(hour_angle)
        y = CY + (RY * 0.45) * t * math.sin(hour_angle)
        plot(x, y, 'H')

    # Draw minute hand (medium)
    min_angle = math.radians(min_ * 6 - 90)
    for i in range(1, 12):
        t = i / 12
        x = CX + (RX * 0.72) * t * math.cos(min_angle)
        y = CY + (RY * 0.72) * t * math.sin(min_angle)
        plot(x, y, 'M')

    # Draw second hand (long)
    sec_angle = math.radians(sec * 6 - 90)
    for i in range(1, 16):
        t = i / 16
        x = CX + (RX * 0.88) * t * math.cos(sec_angle)
        y = CY + (RY * 0.88) * t * math.sin(sec_angle)
        plot(x, y, 'S')

    # Center dot
    canvas[CY][CX] = 'O'

    # Build output
    lines = [''.join(row) for row in canvas]
    time_str = time.strftime("%H:%M:%S", now)
    legend = "  H=שעות  M=דקות  S=שניות"

    output = '\n'.join(lines)
    output += f"\n\n         {time_str}\n{legend}\n"
    output += "\n  לסיום לחץ Ctrl+C"
    return output

def main():
    # Enable UTF-8 for Hebrew in PowerShell
    if sys.platform == 'win32':
        sys.stdout.reconfigure(encoding='utf-8')

    print("שעון אנלוגי - מתחיל...")
    time.sleep(0.5)

    try:
        while True:
            clock_str = draw_clock()
            # Clear screen
            os.system('cls' if os.name == 'nt' else 'clear')
            print(clock_str)
            time.sleep(1)
    except KeyboardInterrupt:
        os.system('cls' if os.name == 'nt' else 'clear')
        print("השעון נעצר.")

if __name__ == "__main__":
    main()