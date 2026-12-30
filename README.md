# Outlook 邮件插件

通过 Microsoft Graph 收发当前用户的 Outlook 邮件。适用于 Microsoft 365 国际版和个人 outlook.com 邮箱，不支持世纪互联版。

| 工具 | 作用 | 默认状态 |
|---|---|---|
| `outlook_mail_search` | 按关键词、时间、文件夹、是否未读查找邮件 | 开启 |
| `outlook_mail_read` | 看一封邮件的正文和附件列表 | 开启 |
| `outlook_mail_save_attachment` | 把附件存进对话的工作区 | 开启 |
| `outlook_mail_send` | 发送新邮件，可带附件 | 关闭，要单独开启 |
| `outlook_mail_reply` | 回复或全部回复 | 关闭，要单独开启 |

发送和回复每次都会弹窗，列出发件人、全部收件人、主题、附件和正文，用户点“允许”才发出。正文和附件名来自 AI，请核对后再点。

## 安装

1. 按开发指南 4.3 把 `outlook-mail.tar.gz`（生成方法见“打包”）传到服务器并解压到 `custom-plugins`。
2. 按 4.4 安装，来源路径填 `/data/claw-company/custom-plugins/outlook-mail`。
3. 按下面的“配置”填写连接，再按 4.5 绑定到员工。
4. 要发邮件时，在员工配置的“功能”里打开“发送”和“回复”两个工具（指南 6.5）。

插件没有第三方依赖，服务器不需要访问 npm。服务器要能访问 `login.microsoftonline.com` 和 `graph.microsoft.com`。

## 配置

| | 企业统一授权（推荐） | 个人授权 |
|---|---|---|
| 谁来填 | 管理员填一次，所有人可用 | 每人填自己的 |
| 有效期 | 到客户端密码过期为止 | 刷新令牌最长 90 天，到期要重新取得 |
| 适合 | 公司的 Microsoft 365 | 个人邮箱、小范围试用 |

### 企业统一授权

1. 打开 [Microsoft Entra 管理中心](https://entra.microsoft.com)，“应用注册”里新建应用，账户类型选“仅此组织目录”。记下“应用程序(客户端) ID”和“目录(租户) ID”。
2. 在“证书和密码”里新建客户端密码，复制它的“值”。
3. 给应用授权，二选一：
   - **只开放部分邮箱（推荐）**：不要在 Entra 里加邮件权限，用下面的 Exchange 命令授权。
   - **开放全公司邮箱**：在“API 权限”里添加 Microsoft Graph 的**应用程序权限** `Mail.Read` 和 `Mail.Send`，再点“代表组织授予管理员同意”。这样客户端密码一旦泄露，全公司的邮件都能被读取。
4. 在 BetterBuddy 里按指南 8.4 的“做法一”新建连接，“使用方式”选“企业统一授权”，填上面三项，并关掉“允许个人配置”。

只开放一个组的邮箱，由 Exchange 管理员在 Exchange Online PowerShell 里执行。两个 ID 要从“企业应用程序”页面取，不是“应用注册”页面：

```powershell
New-ServicePrincipal -AppId <应用程序 ID> -ObjectId <对象 ID> -DisplayName "BetterBuddy Mail"
$group = Get-DistributionGroup "BetterBuddy 用户"
New-ManagementScope -Name "BetterBuddy Mail" -RecipientRestrictionFilter "MemberOfGroup -eq '$($group.DistinguishedName)'"
New-ManagementRoleAssignment -App <应用程序 ID> -Role "Application Mail.Read" -CustomResourceScope "BetterBuddy Mail"
New-ManagementRoleAssignment -App <应用程序 ID> -Role "Application Mail.Send" -CustomResourceScope "BetterBuddy Mail"
Test-ServicePrincipalAuthorization -Identity <应用程序 ID> -Resource user@example.com
```

嵌套组里的成员不算在内。Entra 里已经同意过 `Mail.Read`、`Mail.Send` 时要先撤销，两边的权限是相加的，不撤销就起不到限制作用。

### 用户和邮箱怎么对应

插件用 BetterBuddy 识别出的当前用户决定打开哪个邮箱，AI 不能指定。登录名是邮箱时直接使用；不是邮箱时（例如 `admin`），在“账号对照表”里写 `admin=zhang.san@example.com`，多个用逗号分开。从 Teams、钉钉等渠道来的用户，等号左边写平台账号 ID，工具提示“没有对应的邮箱”时会显示这个 ID。

**启用前请确认：用户不能自己把登录名改成别人的邮箱。** 如果可以改，就能看到别人的邮件。

邮箱地址要和这个用户的“用户主体名称”（UPN）一致。两者不同的用户，先单独测试。

### 个人授权

1. 管理员新建应用，在“身份验证”里添加“移动和桌面应用程序”平台，重定向 URI 填 `http://localhost`。
2. 在“API 权限”里添加 Microsoft Graph 的**委托的权限** `Mail.Read`、`Mail.Send`、`User.Read`、`offline_access`。
3. 每个人在自己的电脑上运行 `node scripts/get-refresh-token.mjs`，用浏览器登录后得到刷新令牌。
4. 按指南 8.4 的“做法二”新建自己的连接，“使用方式”选“个人授权”，填刷新令牌，“允许使用的登录名”填自己的登录名。不在名单里的人即使用到这份连接，也会被拒绝。

## 限制

- 只发纯文本正文。回复时附上的原文也是纯文本，不保留格式和图片。
- 附件合计不超过 2 MB；更大的文件要申请能修改邮箱的 `Mail.ReadWrite` 权限，所以没有做，可以改发共享链接。
- 不能删除、移动邮件，也不能标为已读，因为没有申请这些权限。
- 定时任务、不能弹窗的渠道里只能查邮件，不能发送。渠道群聊里全部拒绝。
- 插件识别不出网页群聊，绑定了它的员工不要拉进群聊，否则群里的人能看到邮件内容。
- 保存下来的附件没有查过病毒。

## 修改和测试

```
npm install
npm run check
npm test
```

`npm test` 用模拟的接口运行，不会真的收发邮件。`lib/shared.ts`、`lib/mime.ts`、`lib/workspace.ts` 和 [Gmail 邮件插件](https://github.com/junsondt/betterbuddy-google-mail)里的相同，修改时两边一起改。

目前只用模拟接口测试过，正式使用前请先在测试环境用真实邮箱验证。

## 打包

先提交修改，再执行：

```
git archive --prefix=outlook-mail/ -o outlook-mail.tar.gz HEAD
```

不要把令牌、客户端密码或服务账号密钥提交到这个仓库。

## 登录失败时

在后端日志里找 `[plugin:outlook-mail]`，`failed auth` 后面是错误码：

- `AADSTS7000215`：客户端密码不对，常见的是填成了“机密 ID”。
- `AADSTS7000222`：客户端密码过期。
- `AADSTS700016`：应用程序 ID 或租户 ID 不对。
- `AADSTS700082`、`AADSTS50173`：刷新令牌过期或被撤销，重新取得。
