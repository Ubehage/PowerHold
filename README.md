# PowerHold (1.0.1)

A small, **portable** tool for Windows that keeps the PC awake and the display on during long stress runs, so a test is never cut short because Windows went to sleep.  
PowerHold also shows what Windows would otherwise do next, and when: sleep, turn the display off or start the screensaver.

---

## Screenshots

### Holding sleep and display on a timer

![PowerHold - holding sleep and display, 1:28:58 left](./screenshot1.png)

### Not holding: what Windows will do next

![PowerHold - not holding, the bars show how close each event is](./screenshot2.png)

### The command line

![PowerHold - the command line help](./screenshot3.png)

---

## Features

- **Keep the PC awake:** Windows does not go to sleep while PowerHold holds.
- **Keep the display on:** the display stays on, and on Windows 7 and later the screensaver does not start.
- **Until stopped or on a timer:** hold until you click Release, or for 1 to 1440 minutes; the status bar
  counts down.
- **See what Windows would do:** for sleep, display off and the screensaver, PowerHold shows the timeout
  from your power plan and a bar of how close it is: green, yellow from 70%, red from 90%, with the time
  left. A held event says **HELD**.
- **Command line:** start holding at once, choose what to hold, set a timer, start minimized and close by
  itself when the time is up. Handy in a batch file before a stress run.
- **Changes nothing:** PowerHold never touches your power plan or your screensaver settings. A hold ends
  when PowerHold ends, even if it is killed or crashes, so it cannot leave your PC stuck awake.
- **Portable:** No installation required. Preferences are saved in the Windows registry for your
  convenience, but no other changes are made to your PC.

---

## Usage

1. **Choose what to hold:**
   - **Keep the PC awake:** no sleep.
   - **Keep the display on:** no display off (and no screensaver on Windows 7 and later).
2. **Choose how long:**
   - **Until stopped:** until you click Release or close PowerHold.
   - **Timer:** for the number of minutes you set.
3. **Keep this window on top (optional):** keeps PowerHold in front of other windows.
4. **Click HOLD.** The options are locked while PowerHold holds.
5. **Click RELEASE** to let Windows sleep again, or simply close PowerHold.

---

## Command line

```
PowerHold.exe [options]

/hold        Start holding at once.
/system      Keep the PC awake.
/display     Keep the display on.
/minutes:N   Hold for N minutes (1-1440).
/min         Start minimized.
/exit        Close when a timed hold ends.
/?           Show the options.
```

Options can be given in any order and in any case, with `/` or `-`. Without `/system` and `/display`, the
choice in the window is used. Options given on the command line are not saved as the new defaults.

Example: hold the display for an hour, minimized, and close afterwards:

```
PowerHold.exe /hold /display /minutes:60 /min /exit
```

---

## Notes

- **Not blocked:** closing the lid of a laptop, pressing the power button, choosing Sleep yourself, and
  a lock-screen policy set by your company. Windows does those whatever a program asks.
- **Windows XP and Vista:** both holds work, but the display hold cannot stop the screensaver there.
  PowerHold says so in the window and does not show the screensaver as held.
- Tested on Windows 10 and Windows XP.

---

## Recent changes

(1.0.1):
- Keeps Windows' common controls library loaded until PowerHold has closed, so that closing cannot crash it.

(1.0.0):
- First release.

---

## License

[MIT License](LICENSE)  
Copyright © Ubehage

---

## Credits

Created by Ubehage  
[GitHub Profile](https://github.com/Ubehage)
