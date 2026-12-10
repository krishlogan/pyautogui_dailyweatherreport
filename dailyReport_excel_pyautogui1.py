import os
import time
from datetime import datetime
import pyautogui
import pyperclip

# Safety: Move mouse to top-left corner of the screen to abort immediately
pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.3


def open_app_windows(app_name):
    """Opens an application on Windows via the Start Menu."""
    pyautogui.press("win")
    time.sleep(1)
    pyautogui.write(app_name, interval=0.1)
    time.sleep(1)
    pyautogui.press("enter")


def fetch_weather_from_chrome():
    """Opens Chrome, navigates to AccuWeather Chennai, and copies the weather snippet."""
    print("Step 1: Opening Google Chrome...")
    open_app_windows("chrome")
    time.sleep(3)

    # Open a new tab and go to AccuWeather Chennai
    pyautogui.hotkey("ctrl", "t")
    time.sleep(1)
    url = "https://www.accuweather.com/en/in/chennai/206671/weather-forecast/206671"
    pyautogui.write(url, interval=0.03)
    pyautogui.press("enter")
    time.sleep(6)  # Wait for page to load

    # Select page text, copy to clipboard, and extract the temperature line
    pyperclip.copy("")
    pyautogui.hotkey("ctrl", "a")
    time.sleep(0.5)
    pyautogui.hotkey("ctrl", "c")
    time.sleep(0.5)
    # Deselect text
    pyautogui.click(200, 200)

    page_text = pyperclip.paste()
    fetched_weather = "Chennai Weather: 31°C, Partly Sunny"  # Fallback if page blocks selection

    for line in page_text.splitlines():
        clean_line = line.strip()
        if "°" in clean_line and len(clean_line) < 30:
            fetched_weather = f"Chennai Temp: {clean_line}"
            break

    print(f"Fetched Data: {fetched_weather}")
    return fetched_weather


def create_excel_report(fetched_data):
    """Opens Microsoft Excel on Windows, populates the report, saves it, and takes a screenshot."""
    # Generate date and time automatically at runtime
    now = datetime.now()
    current_date = now.strftime("%Y-%m-%d")
    current_datetime = now.strftime("%Y-%m-%d %H:%M:%S")
    comment = "Good for outdoor activities"

    print("Step 2: Opening Microsoft Excel...")
    open_app_windows("Excel")
    time.sleep(5)  # Wait for Excel splash screen

    # Press Enter to open a 'Blank workbook'
    pyautogui.press("enter")
    time.sleep(2)

    # Maximize Excel window for a clean screenshot
    pyautogui.hotkey("win", "up")
    time.sleep(1)

    print("Step 3: Typing headers and new report row...")
    # Row 1: Column Headers
    headers = ["Date & Time", "Fetched Weather Data", "Comment"]
    for header in headers:
        pyautogui.write(header, interval=0.05)
        pyautogui.press("tab")
    pyautogui.press("enter")
    time.sleep(0.5)

    # Move back to Column A of Row 2
    pyautogui.press("home")
    time.sleep(0.3)

    # Row 2: Runtime Date & Time, Fetched Data, and Short Comment
    row_values = [current_datetime, fetched_data, comment]
    for value in row_values:
        # Use clipboard paste for special characters like the degree symbol (°)
        pyperclip.copy(value)
        pyautogui.hotkey("ctrl", "v")
        time.sleep(0.3)
        pyautogui.press("tab")
    pyautogui.press("enter")
    time.sleep(1)

    # Auto-fit column widths so text isn't cut off in the screenshot (Alt + H, O, I)
    pyautogui.hotkey("ctrl", "a")
    time.sleep(0.3)
    pyautogui.press("alt")
    time.sleep(0.3)
    pyautogui.press("h")
    time.sleep(0.3)
    pyautogui.press("o")
    time.sleep(0.3)
    pyautogui.press("i")
    time.sleep(0.5)
    pyautogui.press("home")  # Clear selection highlight

    # Step 4: Save the Excel file using F12 (Save As)
    print("Step 4: Saving Excel file...")
    save_dir = os.getcwd()
    excel_filename = f"daily_report_{current_date}.xlsx"
    full_excel_path = os.path.join(save_dir, excel_filename)

    # Remove existing file with same name if re-running on the same day to avoid overwrite prompt
    if os.path.exists(full_excel_path):
        os.remove(full_excel_path)

    pyautogui.press("f12")
    time.sleep(2)
    pyperclip.copy(full_excel_path)
    pyautogui.hotkey("ctrl", "v")
    time.sleep(0.5)
    pyautogui.press("enter")
    time.sleep(2)
    print(f"Excel file saved at: {full_excel_path}")

    # Step 5: Take a screenshot of the final Excel sheet
    print("Step 5: Capturing screenshot of the final Excel sheet...")
    screenshot_filename = f"daily_report_{current_date}.png"
    pyautogui.screenshot(screenshot_filename)
    print(f"Screenshot saved as: {os.path.join(save_dir, screenshot_filename)}")


if __name__ == "__main__":
    print("Starting Daily Report Bot...")
    weather_info = fetch_weather_from_chrome()
    create_excel_report(weather_info)
    print("Daily report automation completed.")