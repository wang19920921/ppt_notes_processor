PPT备注导入导出工具 / PPT Notes Import and Export Tool
====================================================

用途 / Purpose
--------------
这个工具可以在 Windows 环境中处理 PPTX 的每页备注：

This tool handles speaker notes for each slide in a PPTX file on Windows:

1. 将每张 PPT 的备注导出到一个 UTF-8 txt 文件，并标好页码。
   Export speaker notes from every slide to a UTF-8 txt file, with slide numbers clearly marked.

2. 将格式正确的 txt 文件按页码导回 PPTX，覆盖每页备注。
   Import a correctly formatted txt file back into a PPTX file, replacing the notes on each slide by slide number.

工具只修改每页备注中的正文内容，不修改幻灯片正文、图片、版式或动画。

The tool only changes the body text in slide notes. It does not change slide content, images, layouts, or animations.


运行环境 / Requirements
-----------------------
- Windows
- Python 3.9 或更高版本 / Python 3.9 or later
- 不需要安装第三方 Python 库 / No third-party Python packages are required


导出备注 / Export Notes
-----------------------
双击或运行：

Double-click or run:

  export_notes.bat

运行后会提示：

After running, the tool will ask:

  请输入需要导出备注的PPT完整路径；直接回车则使用当前脚本目录下唯一的PPT：

English meaning:

  Please enter the full path of the PPT to export notes from. Press Enter directly to use the only PPT in the current script folder.

规则：

Rules:

- 如果输入 PPT 完整路径，则导出该 PPT 的备注。
  If a full PPT path is entered, notes will be exported from that PPT.

- 如果直接回车，则工具会查找当前脚本目录下唯一的 .pptx 文件。
  If you press Enter directly, the tool will look for the only .pptx file in the current script folder.

- 如果当前脚本目录下没有 PPT，或存在多个 PPT，工具会报错。
  If there is no PPT, or more than one PPT, in the current script folder, the tool will report an error.

- 导出的 txt 会自动放在 PPT 同一目录下。
  The exported txt file will be saved in the same folder as the PPT.

- 导出文件名自动命名为：原PPT名_备注.txt
  The exported file name will be: OriginalPPTName_备注.txt

也可以从命令行直接传入路径：

You can also pass the path directly from the command line:

  export_notes.bat "C:\path\input.pptx"


TXT格式 / TXT Format
--------------------
导出的 txt 格式如下：

The exported txt file uses this format:

===== Slide 1 =====
第一页备注内容
Notes for slide 1

第二段备注内容
Second paragraph for slide 1

===== Slide 2 =====
第二页备注内容
Notes for slide 2

规则：

Rules:

- 每页必须保留标题格式：===== Slide N =====
  Keep the slide header format exactly as: ===== Slide N =====

- 每张 PPT 都需要有一个对应区块。
  Every slide must have one corresponding section.

- 段落之间用空行分隔。
  Use a blank line between paragraphs.

- 请保存为 UTF-8 编码。
  Save the txt file in UTF-8 encoding.


导入备注 / Import Notes
-----------------------
双击或运行：

Double-click or run:

  import_notes.bat

运行后会依次提示：

After running, the tool will ask for these paths in order:

  请输入备注TXT完整路径；直接回车则使用当前脚本目录下唯一的TXT：
  请输入导入目标PPT完整路径；直接回车则使用当前脚本目录下唯一的PPT：

English meaning:

  Please enter the full path of the notes TXT. Press Enter directly to use the only TXT in the current script folder.
  Please enter the full path of the target PPT. Press Enter directly to use the only PPT in the current script folder.

规则：

Rules:

- 如果输入备注 TXT 完整路径和目标 PPT 完整路径，则按输入路径执行。
  If both the notes TXT path and target PPT path are entered, the tool will use those paths.

- 如果直接回车，则工具会查找当前脚本目录下唯一的 txt 文件和唯一的 pptx 文件。
  If you press Enter directly, the tool will look for the only txt file and the only pptx file in the current script folder.

- README.txt 不会被当作备注 txt 文件。
  README.txt will not be treated as a notes txt file.

- 如果当前脚本目录下 txt 或 pptx 不唯一，工具会报错。
  If the txt file or pptx file is not unique in the current script folder, the tool will report an error.

- 导入不会直接覆盖目标 PPT，而是自动生成一个新文件：
  Import will not directly overwrite the target PPT. It will automatically create a new file:

  原PPT名_备注已导入.pptx
  OriginalPPTName_备注已导入.pptx

也可以从命令行直接传入路径：

You can also pass paths directly from the command line:

  import_notes.bat "C:\path\notes.txt" "C:\path\input.pptx"

如需指定输出 PPT：

To specify the output PPT:

  python ppt_notes_tool.py import "C:\path\notes.txt" "C:\path\input.pptx" "C:\path\output.pptx"


日志和退出 / Logs and Exit
--------------------------
- 导出和导入过程中会输出中文日志。
  Chinese logs will be printed during export and import.

- 任务完成或报错后，窗口不会直接关闭。
  After the task finishes or an error occurs, the console window will not close immediately.

- 按回车键后窗口才会退出。
  Press Enter to close the window.


注意事项 / Notes
----------------
- 如果某一页 PPT 内部没有 notes part，导入会停止。
  If a slide has no internal notes part, the import process will stop.

- 解决方法：用 PowerPoint 打开该 PPT，在对应页随便添加一条备注并保存，然后重新运行工具。
  Solution: open the PPT in PowerPoint, add any note to that slide, save the file, and run the tool again.

- 建议导入前备份原 PPT。
  It is recommended to back up the original PPT before importing notes.
