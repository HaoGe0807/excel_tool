# Git认证问题解决方案

## 问题说明
GitHub已经不再支持密码认证，需要使用Personal Access Token (PAT)或SSH密钥。

## 方案1：使用Personal Access Token (PAT) - 推荐

### 步骤1：创建Personal Access Token
1. 登录GitHub
2. 点击右上角头像 → Settings
3. 左侧菜单选择 "Developer settings"
4. 选择 "Personal access tokens" → "Tokens (classic)"
5. 点击 "Generate new token" → "Generate new token (classic)"
6. 填写信息：
   - Note: excel_tool (描述用途)
   - Expiration: 选择过期时间（建议90天或更长）
   - 勾选权限：至少勾选 `repo` (完整仓库权限)
7. 点击 "Generate token"
8. **重要**：复制生成的token（只显示一次，请保存好）

### 步骤2：使用Token推送代码
当Git提示输入密码时，使用Token代替密码：

```bash
cd /Users/wuyuhao.29/Documents/java_workspace/excel_tool
git push origin master
```

输入信息：
- Username: wuyuhao29
- Password: [粘贴你的Personal Access Token]

### 步骤3：保存凭据（可选）
为了避免每次都输入，可以配置Git凭据助手：

```bash
# macOS
git config --global credential.helper osxkeychain

# 或者使用缓存（15分钟）
git config --global credential.helper cache
```

---

## 方案2：使用SSH密钥

### 步骤1：检查是否已有SSH密钥
```bash
ls -al ~/.ssh
```

### 步骤2：如果没有，生成SSH密钥
```bash
ssh-keygen -t ed25519 -C "your_email@example.com"
# 按回车使用默认路径
# 可以设置密码或直接回车（不设置密码）
```

### 步骤3：复制公钥
```bash
cat ~/.ssh/id_ed25519.pub
# 复制输出的内容
```

### 步骤4：添加到GitHub
1. GitHub → Settings → SSH and GPG keys
2. 点击 "New SSH key"
3. Title: 填写描述（如：MacBook）
4. Key: 粘贴刚才复制的公钥
5. 点击 "Add SSH key"

### 步骤5：更改远程仓库URL为SSH
```bash
cd /Users/wuyuhao.29/Documents/java_workspace/excel_tool
git remote set-url origin git@github.com:HaoGe0807/excel_tool.git
```

### 步骤6：测试连接
```bash
ssh -T git@github.com
# 应该显示：Hi HaoGe0807! You've successfully authenticated...
```

### 步骤7：推送代码
```bash
git push origin master
```

---

## 推荐方案
建议使用**方案1（PAT）**，因为：
- 设置更简单
- 可以设置过期时间
- 可以随时撤销
- 不需要配置SSH密钥

## 快速命令
如果选择方案1，创建Token后直接运行：

```bash
cd /Users/wuyuhao.29/Documents/java_workspace/excel_tool
git push origin master
# 用户名：wuyuhao29
# 密码：粘贴你的Personal Access Token
```

