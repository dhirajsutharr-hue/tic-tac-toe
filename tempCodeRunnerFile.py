import random
import tkinter as tk
from tkinter import messagebox, simpledialog
from functools import partial
import csv, os
from openpyxl import Workbook, load_workbook
import time
import winsound  # For sound effects on Windows (for other OS, you can use pygame or similar libraries)

sign = 0
board = [[" " for _ in range(3)] for _ in range(3)]
history_csv = "game_history.csv"
leaderboard_csv = "leaderboard.csv"
history_excel = "game_history.xlsx"
leaderboard_excel = "leaderboard.xlsx"

# Timer variables
start_time = 0
timer_running = False

# Ensure Excel files exist
def init_excel_files():
    if not os.path.exists(history_excel):
        wb = Workbook()
        ws = wb.active
        ws.title = "History"
        ws.append(["Winner", "Game Type"])
        wb.save(history_excel)
    if not os.path.exists(leaderboard_excel):
        wb = Workbook()
        ws = wb.active
        ws.title = "Leaderboard"
        ws.append(["Player", "Wins"])
        wb.save(leaderboard_excel)

# Write game history to CSV and Excel
def write_history(winner, game_type):
    with open(history_csv, 'a', newline='') as file:
        csv.writer(file).writerow([winner, game_type])
    wb = load_workbook(history_excel)
    wb.active.append([winner, game_type])
    wb.save(history_excel)

# Update leaderboard in CSV and Excel
def update_leaderboard(winner):
    leaderboard = {}
    try:
        with open(leaderboard_csv, 'r') as file:
            for row in csv.reader(file):
                leaderboard[row[0]] = int(row[1])
    except FileNotFoundError:
        pass

    leaderboard[winner] = leaderboard.get(winner, 0) + 1

    with open(leaderboard_csv, 'w', newline='') as file:
        csv.writer(file).writerows(leaderboard.items())

    wb = load_workbook(leaderboard_excel)
    ws = wb.active
    players = [row[0].value for row in ws.iter_rows(min_row=2)]
    if winner in players:
        for row in ws.iter_rows(min_row=2):
            if row[0].value == winner:
                row[1].value += 1
    else:
        ws.append([winner, 1])
    wb.save(leaderboard_excel)

# Show leaderboard window
def display_leaderboard():
    win = tk.Toplevel()
    win.title("Leaderboard")
    try:
        with open(leaderboard_csv, 'r') as file:
            leaderboard = sorted([(row[0], int(row[1])) for row in csv.reader(file)], key=lambda x: x[1], reverse=True)
        text = "\n".join([f"{p}: {w}" for p, w in leaderboard])
    except FileNotFoundError:
        text = "No leaderboard data available."
    tk.Label(win, text="Leaderboard:\n" + text, font=('Arial', 12)).pack()

# Show game history window
def display_history():
    win = tk.Toplevel()
    win.title("Game History")
    try:
        with open(history_csv, 'r') as file:
            history = "\n".join([f"{row[0]} won in {row[1]}" for row in csv.reader(file)])
    except FileNotFoundError:
        history = "No history available."
    tk.Label(win, text="Game History:\n" + history, font=('Arial', 12)).pack()

# Play sound effect (Windows)
def play_sound():
    winsound.Beep(1000, 500)  # Frequency: 1000 Hz, Duration: 500ms

# Check for winner
def check_winner(b, l):
    return any(all(b[i][j] == l for j in range(3)) for i in range(3)) or \
           any(all(b[j][i] == l for j in range(3)) for i in range(3)) or \
           all(b[i][i] == l for i in range(3)) or all(b[i][2-i] == l for i in range(3))

# Is board full
def isfull():
    return all(cell != ' ' for row in board for cell in row)

# Handle player move
def get_text(i, j, gb, l1, l2, game_type):
    global sign
    if board[i][j] == ' ':
        board[i][j] = "X" if sign % 2 == 0 else "O"
        btn[i][j].config(text=board[i][j])
        l1.config(state=tk.DISABLED if sign % 2 == 0 else tk.ACTIVE)
        l2.config(state=tk.ACTIVE if sign % 2 == 0 else tk.DISABLED)
        sign += 1
        play_sound()

    if check_winner(board, "X"):
        end_game(gb, "Player 1", game_type)
    elif check_winner(board, "O"):
        end_game(gb, "Player 2", game_type)
    elif isfull():
        end_game(gb, "Tie", game_type)

# Handle computer move
def get_text_pc(i, j, gb, l1, l2, game_type):
    global sign
    if board[i][j] == ' ':
        board[i][j] = "X" if sign % 2 == 0 else "O"
        btn[i][j].config(text=board[i][j])
        l1.config(state=tk.DISABLED if sign % 2 == 0 else tk.ACTIVE)
        l2.config(state=tk.ACTIVE if sign % 2 == 0 else tk.DISABLED)
        sign += 1
        play_sound()

    if check_winner(board, "X"):
        end_game(gb, "Player", game_type)
    elif check_winner(board, "O"):
        end_game(gb, "Computer", game_type)
    elif isfull():
        end_game(gb, "Tie", game_type)
    elif sign % 2 != 0:
        x, y = random.choice([(i, j) for i in range(3) for j in range(3) if board[i][j] == ' '])
        get_text_pc(x, y, gb, l1, l2, game_type)

# End game logic with "Play Again" prompt
def end_game(gb, winner_name, game_type):
    gb.destroy()
    write_history(winner_name, game_type)
    if winner_name != "Tie":
        messagebox.showinfo("Winner", f"{winner_name} won the match")
        update_leaderboard(winner_name)
    else:
        messagebox.showinfo("Tie Game", "It's a tie!")
    show_play_again()

# Show play again window
def show_play_again():
    win = tk.Tk()
    win.title("Game Over")
    tk.Label(win, text="Do you want to play again?", font=('Arial', 12)).pack(pady=10)
    tk.Button(win, text="Play Again", command=lambda: [win.destroy(), play()], bg="green", fg="white", width=20).pack(pady=5)
    tk.Button(win, text="Exit", command=win.destroy, bg="red", fg="white", width=20).pack(pady=5)

# Game board for 2 players
def gameboard_pl(gb, l1, l2, game_type):
    global btn
    btn = []
    for i in range(3):
        btn.append([])
        for j in range(3):
            cmd = partial(get_text, i, j, gb, l1, l2, game_type)
            b = tk.Button(gb, bd=5, height=4, width=8, command=cmd)
            b.grid(row=i+3, column=j)
            btn[i].append(b)
    gb.mainloop()

# Game board for player vs computer
def gameboard_pc(gb, l1, l2, game_type):
    global btn
    btn = []
    for i in range(3):
        btn.append([])
        for j in range(3):
            cmd = partial(get_text_pc, i, j, gb, l1, l2, game_type)
            b = tk.Button(gb, bd=5, height=4, width=8, command=cmd)
            b.grid(row=i+3, column=j)
            btn[i].append(b)
    gb.mainloop()

# Single Player
def withpc(root):
    root.destroy()
    gb = tk.Tk()
    gb.title("Tic Tac Toe - Player vs Computer")
    l1 = tk.Button(gb, text="Player : X", width=10)
    l1.grid(row=1, column=1)
    l2 = tk.Button(gb, text="Computer : O", width=10, state=tk.DISABLED)
    l2.grid(row=2, column=1)
    gameboard_pc(gb, l1, l2, "Player vs Computer")

# Multiplayer
def withplayer(root):
    root.destroy()
    gb = tk.Tk()
    gb.title("Tic Tac Toe - Multiplayer")
    l1 = tk.Button(gb, text="Player 1 : X", width=10)
    l1.grid(row=1, column=1)
    l2 = tk.Button(gb, text="Player 2 : O", width=10, state=tk.DISABLED)
    l2.grid(row=2, column=1)
    gameboard_pl(gb, l1, l2, "Player vs Player")

# Main menu
def play():
    global sign, board
    sign = 0
    board = [[" " for _ in range(3)] for _ in range(3)]
    init_excel_files()
    menu = tk.Tk()
    menu.geometry("300x300")
    menu.title("Tic Tac Toe")

    tk.Label(menu, text="---Welcome to Tic Tac Toe---", bg="red", fg="yellow", width=30, font='Arial', bd=5).pack()
    tk.Button(menu, text="Single Player", command=partial(withpc, menu), bg="red", fg="yellow", width=30, font='Arial', bd=5).pack()
    tk.Button(menu, text="Multi Player", command=partial(withplayer, menu), bg="red", fg="yellow", width=30, font='Arial', bd=5).pack()
    tk.Button(menu, text="Leaderboard", command=display_leaderboard, bg="red", fg="yellow", width=30, font='Arial', bd=5).pack()
    tk.Button(menu, text="History", command=display_history, bg="red", fg="yellow", width=30, font='Arial', bd=5).pack()
    tk.Button(menu, text="Exit", command=menu.quit, bg="red", fg="yellow", width=30, font='Arial', bd=5).pack()

    menu.mainloop()

if __name__ == "__main__":
    play()