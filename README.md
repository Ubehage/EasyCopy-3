# EasyCopy 3 (v3.1.3)

A small, **portable** file copier for Windows. It copies files and folders as
fast as the disks allow, handles every error on the way, and always lets the copy go on, even when the
source is a dying disk.

EasyCopy began in the 1990s as **SafeCopy**, made for one job: rescuing data from a failing disk. It copied a
folder, ignored every error, and when a file could not be read any further, it kept the part it had and moved
on to the next file. EasyCopy v2 added copy jobs and options. **EasyCopy3** is a rewrite from scratch, with
the same promise.

---

## Screenshots

### The job list: one job copying, one waiting for the same disk, one ready

![EasyCopy3 - the main window with three jobs](./screenshot1.png)

### A job copying

![EasyCopy3 - the copy window of a running job](./screenshot2.png)

### A read error: the job list shows that the job needs you, and the dialog asks

![EasyCopy3 - the read error dialog](./screenshot3.png)

---

## Features

- **Every error is handled.** When something fails, a dialog offers only the answers that make sense for
  that error: Retry, Skip file, Ignore, Overwrite or Cancel job. Two check boxes answer all errors of that
  kind, or all errors, the same way from then on. Nothing ever hangs on a bad spot.
- **Ignore all errors (the SafeCopy mode):** turn it on before or during a copy, and nothing stops or waits
  again. A file that can't be read any further is cut off at the bad spot, and the copy goes on with the
  next file. Turn it off again at any time.
- **Every error is counted** in the copy window, so you know exactly what was lost. You can also have each
  job write its errors (ignored ones too) to a log file you pick.
- **The source is never harmed by accident.** It is only read: opened read-only and shared, never changed or
  locked, and read as few times as possible. Deleting the source after copying is an option you must turn
  on, and deleting it even after errors is a separate option that warns you first.
- **Fast:** large files are copied in big unbuffered blocks, small files by Windows' own fast copy, and
  nothing waits unless it must.
- **Copy jobs:** a job is a list of files and folders, each with its own target folder and options. Make as
  many jobs as you like and save them for next time.
- **Several jobs at once:** each job runs in its own window. Jobs that use different disks run side by side;
  a job that needs a disk another job is using waits in line and starts when that job ends.
- **Options per source:** include subfolders, overwrite without asking, only missing or newer files, reset
  attributes, ignore all errors, verify the copy, delete the source after copying (even after errors).
- **Shut down at end:** the PC shuts down when the job is done, after a 10 second countdown you can cancel.
  If other jobs are still running, it waits for them, and you can stop them or keep queued jobs from
  starting.
- **Long paths and every language:** file names in any language and paths longer than 260 characters work.
  Targets can be on any drive or on a network share.
- **Hidden jobs:** a job can run with its window hidden and be shown from the job list at any time. A job
  that needs you shows a red bar and a warning sign in the list.
- **Drag and drop:** drop files and folders on the source list to add them.
- **Portable:** one EXE, nothing to install. Windows asks for admin rights once, when the first job starts.

---

## Usage

1. **Make a job:** click **New job** and give it a name.
2. **Add what to copy:** drop files and folders on the list, or use **Add folder...** and **Add files...**.
3. **Set the target** for the selected sources: type a folder or pick one with **...**, and choose the
   options. Each source keeps its own target and options; select several to change them together.
4. **Click Start job** (or **Start all**). Windows asks for admin rights the first time. A job is ready to
   start when every source has a valid target; until then the list says "Needs a target".
5. **Watch it in the copy window:** pause, stop, turn "Ignore all errors" on or off, or choose "Shut down at
   end". The window closes by itself when the job is done; the job list shows the result.

**Saving jobs:** a job with unsaved changes gets a **Save** button when you point at it in the list. When
you close EasyCopy3 with unsaved changes, it asks whether to save them. Deleting a job is saved at once. If the PC is shut down while there
are unsaved changes, they are kept as a draft and come back, still unsaved, the next time you start
EasyCopy3.

**From the command line:** `EasyCopy3.exe /start "Job name" "Another job"` opens EasyCopy3 and starts
those saved jobs.

---

## When something fails

| Error | What EasyCopy3 offers |
|---|---|
| A source file can't be read any further (a bad spot) | Retry, **Ignore** (keep what was read and go on), Skip file, Cancel job |
| A source file can't be opened (in use, no rights) | Retry, Skip file, Cancel job |
| The target file can't be made or written (rights, in use, the disk is full) | Retry, Skip file, Cancel job |
| The timestamps or attributes can't be set, or the source can't be deleted | Retry, Ignore, Cancel job |
| The file is already in the target | Overwrite, Skip file, Cancel job |
| The copy differs from the source (Verify after copy) | Retry (copy again), Ignore (keep the copy), Skip file, Cancel job |
| A folder can't be read or made | Retry, Skip folder, Cancel job |

The two check boxes ("Do the same for all errors of this kind", "Do the same for all errors in this job")
repeat the answer you click: Ignore, Skip or Overwrite. "All errors" covers the errors that have that
answer; the others still ask. Retry and Cancel job answer only the error at hand. Turning "Ignore all
errors" off in the copy window makes EasyCopy3 ask about every error again.

---

## Notes

- EasyCopy3 runs its jobs with admin rights, so it can read and write anything. The job list itself runs
  without them, so that drag and drop from Explorer works.
- Saved jobs are kept in `%APPDATA%\Ubehage's EasyCopy3\Jobs.txt`, a plain text file you can also edit by
  hand. The window's position and the copy window's "Keep on top" are saved in the Windows registry. No
  other changes are made to your PC.
- Tested on Windows 10 and Windows 11.

---

## New in version 3

- **One EXE** with no OCX or DLL, and nothing to install or register;
- never hangs on a bad spot, and closes a file at the failing point as SafeCopy did;
- reads the source safely (read-only and shared) and never creates or locks anything there;
- handles Unicode file names and long paths;
- copies the files' timestamps, and runs every job in its own window, side by side when the disks allow;
- has a dark, modern look with its own controls;
- saves its jobs as plain text instead of a scrambled file.

---

## Recent changes

(3.1.3):
- Fixed: a file copied onto itself could be deleted.
- Fixed: a folder copied to a target inside itself was copied into its own copy again and again.
- Fixed: with "delete the source", a file could be lost when two sources with the same name went to the same target.
- Fixed: with "delete the source", a source that changed while it was copied was deleted.
- Fixed: with "delete the source", a source could be deleted before its copy was fully written to the disk.
- Fixed: with "even after errors", the source was also deleted when its cut-off copy was thrown away because the existing target file was kept.

(3.1.2):
- Fixed: a whole CPU core was used while the mouse rested on a scroll bar.

(3.1.1):
- Select sources with the mouse: drag from an empty place in the list to draw a selection rectangle.
- Fixed: "Include subfolders" was shown, and could be changed, for a selected file.

(3.1.0):
- Verify after copy: an option that reads each copy back and compares it with the source. The copy window
  shows a map of the file, green where it matches and red where it differs.
- Delete source after copy now moves the file by renaming it when the target is on the same drive.
- With several sources selected, an option that differs between them shows grey and is left as it is,
  and the target box shows "[multiple selected]".

(3.0.3):
- Fixed: on a nearly full drive, an overwritten file kept the old file's permissions and owner.

(3.0.2):
- Fixed: an overwritten file kept the old file's permissions and owner.

(3.0.1):
- Fixed: an existing file was emptied before the copy started, so a failed copy could lose it.
- Fixed: Retry did not work after a USB disk was unplugged and plugged in again.
- Fixed: a possible crash when closing.

---


## License

[MIT License](LICENSE)  
Copyright © Ubehage

EasyCopy3 is free, and so is its code: use it, change it and share it as you like. If it saves your data,
a donation is welcome (the **Sponsor** button on GitHub).

---

## Credits

Created by Ubehage  
[GitHub Profile](https://github.com/Ubehage)
