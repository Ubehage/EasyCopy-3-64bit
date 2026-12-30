# EasyCopy-64bit (v3.1.3)

A small, **portable** file copier for 64-bit Windows and Linux. It copies files and folders as
fast as the disks allow, handles every error on the way, and always lets the copy go on, even when the source is a
dying disk.

It is [EasyCopy3](https://github.com/Ubehage/EasyCopy-3) as native 64-bit programs, built with
[UBE-Basic](https://github.com/Ubehage/UBE-Basic). It works the same way and has the same version number.

The 64-bit programs are still being tested. The 32-bit EasyCopy3 is the finished program for Windows.

---

## Screenshots

### Windows: one job copying, one waiting for the same disk, one ready

![EasyCopy-64bit on Windows - the main window with three jobs](./screenshot-windows.png)

### Linux: a job that needs an answer, and one waiting for it

![EasyCopy-64bit on Linux - the main window with four jobs](./screenshot-linux.png)

### A read error

![EasyCopy-64bit - the read error dialog](./screenshot-error.png)

---

## Features

- **Every error is handled.** A dialog offers only the answers that make sense for that error: Retry, Skip file,
  Ignore, Overwrite or Cancel job. Two check boxes answer all errors of that kind, or all errors, the same way.
- **Ignore all errors:** nothing stops or waits. A file that can't be read any further is cut off at the bad spot,
  and the copy goes on with the next file. It can be turned on and off during a copy.
- **An error log** for each job, if you want one.
- **The source is only read,** never changed or locked. Deleting it after copying is an option you must turn on.
  With it, each copy is on the disk before its source goes, and a source that changed while it was copied stays.
- **Copy jobs:** a job is a list of files and folders, each with its own target folder and options. Jobs are saved
  for next time.
- **No file is copied onto itself** or a folder into itself, also when two paths lead to the same place.
- **Several jobs at once:** jobs that use different disks run side by side; a job that needs a disk another job is
  using waits in line.
- **Options per source:** include subfolders, overwrite without asking, only missing or newer files, reset
  attributes, ignore all errors, verify the copy, delete the source after copying (even after errors).
- **Shut down at end:** the PC shuts down when the job is done, after a 10 second countdown you can cancel.
- **Hidden jobs,** drag and drop, long paths and file names in every language.
- **Portable:** one file per system, nothing to install.

---

## Usage

1. **Add what to copy:** drop files and folders on the list, or use **Add folder...** and **Add files...**.
2. **Set the target** for the selected sources, and choose the options.
3. **Click Start job** (or **Start all**).
4. **Watch it in the copy window:** pause, stop, turn "Ignore all errors" on or off, or choose "Shut down at end". The
   window closes by itself when the job is done; the job list shows the result.

**From the command line:** `EasyCopy-64bit /start "Job name" "Another job"` opens the program and starts those saved
jobs.

On Linux the file must be allowed to run: `chmod +x EasyCopy-64bit`.

---

## Windows and Linux

| | Windows | Linux |
|---|---|---|
| Rights | Asks for admin rights when the first job starts | Runs with your own rights; start it with `sudo` to copy files only root can read |
| What is copied with a file | Times, attributes | Times, permissions |
| Links to files | Copied as the file they point to; moved as links by "Delete source" on the same disk | Copied as the file they point to; "Delete source" deletes only the link |
| Needs | 64-bit Windows | 64-bit Linux with X11 (or XWayland) |
| Saved jobs | `%APPDATA%\Ubehage's EasyCopy-64bit\Jobs.txt` | `~/.config/Ubehage's EasyCopy-64bit/Jobs.txt` |
| Tested on | Windows 10 | Linux Mint (Cinnamon) |

It keeps its own jobs and settings, and can be used beside EasyCopy3.

---

## Changes

(3.1.3):
- First 64-bit version: the same program as EasyCopy3 3.1.3, for Windows and Linux.

---

## License

[MIT License](LICENSE)  
Copyright © Ubehage

---

## Credits

Created by Ubehage  
[GitHub Profile](https://github.com/Ubehage)
