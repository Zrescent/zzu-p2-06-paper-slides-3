# 方法来源与复用声明

本包为独立实现，未复制外部仓库的源码、模板、测试答案或许可证文本。以下公开原始仓库仅用于方法调研；具体 commit、README/LICENSE/实现核验位置、依赖和限制记录在开发目录 `checks/github-references.md`。

- HKUDS/Paper2Slides（MIT）：参考阶段检查点和 figure/table 索引方法。https://github.com/HKUDS/Paper2Slides
- jxtse/PaperToSlides（根目录未核验到许可证）：仅参考“解析缓存—内容策划—原生输出”的抽象流程，未复用代码。https://github.com/jxtse/PaperToSlides
- inhyeoklee/paper2slides-skill（MIT）：参考机械抽取与代理策划分层、页面剪辑和人工视觉核对。https://github.com/inhyeoklee/paper2slides-skill
- icip-cas/PPTAgent（MIT）：参考输入/产物哈希、过期预览失效、真实应用导出和重开验证。https://github.com/icip-cas/PPTAgent

本包没有引入上述项目的运行时依赖，不执行其脚本。python-pptx、PyMuPDF、Pillow、LibreOffice、PowerPoint 和 Tesseract 各自遵循其原有许可；调用这些工具不改变论文或模板材料的权利归属。原图仅来自用户提供的论文，重绘数据必须绑定用户论文证据。
