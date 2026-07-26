# Claude Desktop MCP 配置指南

## 配置说明

已将 GitHub MCP Server 配置保存到 `claude_desktop_config.json`。

## 安装步骤

### 1. 确认 Claude Desktop 安装位置

Claude Desktop 配置目录：
- **Windows**: `%APPDATA%\Claude\` （即 `C:\Users\你的用户名\AppData\Roaming\Claude\`）
- **macOS**: `~/Library/Application Support/Claude/`
- **Linux**: `~/.config/Claude/`

### 2. 复制配置文件

将 `claude_desktop_config.json` 复制到 Claude 配置目录，并重命名为 `settings.json`：

```powershell
# Windows 示例
copy "claude_desktop_config.json" "%APPDATA%\Claude\settings.json"
```

### 3. 重启 Claude Desktop

关闭并重新打开 Claude Desktop 应用。

### 4. 验证配置

在 Claude Desktop 的对话界面中，你应该能看到 GitHub 相关的工具按钮。

## 配置内容

```json
{
  "mcpServers": {
    "github": {
      "command": "npx",
      "args": ["-y", "@github/github-mcp-server"],
      "env": {
        "GITHUB_PERSONAL_ACCESS_TOKEN": "ghp_..."
      }
    }
  }
}
```

## 注意事项

- 确保已安装 Node.js 和 npx
- 首次使用时会自动下载 `@github/github-mcp-server`
- Token 已配置，请勿将配置文件提交到公共仓库
