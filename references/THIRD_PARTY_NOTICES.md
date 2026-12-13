# 第三方方法与许可边界

本题脚本为独立实现，未复制开源仓库源码，也未捆绑第三方库或其二进制文件。运行时依赖的许可证由各自发行包提供。

方法核验对象：

- **python-pptx**，Copyright (c) 2013 Steve Canny，MIT。采用其公开 API 完成 PPTX、图表工作簿和备注读写。https://github.com/scanny/python-pptx
- **PptxGenJS**，Copyright (c) 2015-2022 Brent Ely，MIT。仅作原生对象与备注分层设计对照，不作为依赖。https://github.com/beautifulai/PptxGenJS
- **office-headless**，Copyright (c) 2019 Michael Hirsch, Ph.D.，MIT。仅参考 LibreOffice 命令行转换方法，不运行或复制其脚本。https://github.com/scivision/office-headless

核验 commit、文件位置和采用决定记录在开发目录 `checks/github-references.md`；该记录不是运行时依赖。
