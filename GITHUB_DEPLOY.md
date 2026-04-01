# GitHub Actions 免费部署指南

## 优势
- **完全免费**：GitHub Actions对公开仓库免费
- **无需服务器**：GitHub托管运行
- **自动定时**：每天自动执行
- **历史记录**：每次运行都有日志和报告存档

## 部署步骤

### 1. 创建GitHub仓库

1. 登录 [github.com](https://github.com)
2. 点击右上角 `+` → `New repository`
3. 仓库名称：`finance-morning-report`
4. 选择 `Public`（公开仓库Actions免费）
5. 点击 `Create repository`

### 2. 上传代码

**方式一：直接上传文件**
1. 在仓库页面点击 `Add file` → `Upload files`
2. 上传以下文件：
   - `morning_report_github.py`
   - `.github/workflows/morning-report.yml`
3. 点击 `Commit changes`

**方式二：使用Git命令**
```bash
# 本地初始化
git init
git add .
git commit -m "Initial commit"

# 关联远程仓库
git remote add origin https://github.com/你的用户名/finance-morning-report.git
git push -u origin main
```

### 3. 配置Secrets（重要）

1. 在仓库页面点击 `Settings` → `Secrets and variables` → `Actions`
2. 点击 `New repository secret`
3. 添加以下secret：

| 名称 | 值 |
|------|-----|
| `PUSHPLUS_TOKEN` | 你的PushPlus Token |

获取PushPlus Token：
- 访问 [pushplus.plus](http://www.pushplus.plus)
- 登录后点击"一对一消息"
- 复制你的Token

### 4. 测试运行

1. 在仓库页面点击 `Actions`
2. 点击左侧 `财经早报自动生成与推送`
3. 点击右侧 `Run workflow` → `Run workflow`
4. 等待运行完成，查看日志

### 5. 查看结果

**微信推送**：
- 运行成功后，微信会自动收到推送

**下载Word报告**：
1. 在Actions运行页面
2. 滚动到最下方 `Artifacts`
3. 点击下载 `财经早报-xxx.zip`

### 6. 定时任务说明

默认每天早上8:00（北京时间）自动运行。

如需修改时间，编辑 `.github/workflows/morning-report.yml`：
```yaml
on:
  schedule:
    # 分钟 小时 * * * (UTC时间)
    # 北京时间 = UTC时间 + 8小时
    # 早上8点 = UTC 0点
    - cron: '0 0 * * *'  # 每天早上8点
    
    # 早上9点 = UTC 1点
    # - cron: '0 1 * * *'
    
    # 晚上8点 = UTC 12点  
    # - cron: '0 12 * * *'
```

### 7. 注意事项

**免费额度**：
- GitHub Actions对公开仓库完全免费
- 每月2000分钟运行时间（足够用）

**定时任务延迟**：
- GitHub的定时任务可能有5-15分钟延迟
- 这是正常现象，不影响使用

**任务失败处理**：
1. 进入Actions页面查看失败日志
2. 常见原因：
   - Secrets未配置或配置错误
   - 网络问题（重新运行即可）

### 8. 更新代码

如需修改报告内容：
1. 修改 `morning_report_github.py`
2. 提交到GitHub
3. 下次自动运行会使用新代码

```bash
git add morning_report_github.py
git commit -m "更新报告内容"
git push
```

## 文件清单

需要上传到GitHub的文件：
```
finance-morning-report/
├── .github/
│   └── workflows/
│       └── morning-report.yml    # Actions配置
├── morning_report_github.py      # 主程序
└── README.md                      # 说明文档（可选）
```

## 完成！

配置完成后，每天早上8点会自动：
1. 生成财经早报Word报告
2. 发送微信推送
3. 保存报告到Artifacts（可下载）

无需开电脑，完全自动化！
