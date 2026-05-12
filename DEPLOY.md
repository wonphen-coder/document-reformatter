# 部署说明

## 方法 1：手动复制（推荐）

将 `d:\R_Work\docx-webapp\document-reformatter` 整个文件夹复制到：

```
C:\Users\wonph\.workbuddy\skills\document-reformatter
```

## 方法 2：使用 PowerShell 命令（如果你有权限）

以管理员身份打开 PowerShell，运行：

```powershell
Copy-Item -Path "d:\R_Work\docx-webapp\document-reformatter" -Destination "C:\Users\wonph\.workbuddy\skills\document-reformatter" -Recurse -Force
```

## 验证部署

部署完成后，检查以下路径是否存在：

```
C:\Users\wonph\.workbuddy\skills\document-reformatter\SKILL.md
```

如果存在，说明部署成功！

## 使用技能

在 Workbuddy 中，你可以通过以下触发词调用这个技能：
- 文档转换
- 格式转换
- 排版
- PDF转Word
- 等等...（详见 SKILL.md 中的完整触发词列表）
