# 实验：通过 Power Automate 发送（`experiment/power-automate` 分支）

> 只在这个实验分支上，不进入公开版本。

## 原理

插件选 **Power Automate** 模式后，不再打开写信标签页，而是把每封邮件 POST 到你自己的 Power Automate 流程；流程用「发送电子邮件 (V2)」从你的 Microsoft 365 邮箱发出，邮件会出现在“已发送邮件”里。

请求内容（JSON）：

```json
{ "to": "a@x.edu", "cc": "b@x.edu;c@x.edu", "bcc": "", "subject": "…", "body": "<div>…HTML…</div>" }
```

- 多个地址用 `;` 分隔；正文由插件把纯文本转成 HTML（保留换行）。
- 逐封发送由插件的后台程序（`background.js`）完成：点了发送后可以切换标签页、关闭插件窗口，发送不受影响；再打开窗口能看到进度，也可以点「停止发送」。
- 每封之间至少间隔 2 秒（Exchange 约每分钟 30 封上限）。
- 某封失败时立刻停下并显示原因；已发出的会记入进度，再点「发送下一批」从失败那封继续。
- 流程网址只存在浏览器本地（单独的存储项），不进导出的方案文件，「清除数据」也不会删除它。

## 流程怎么建

在 <https://make.powerautomate.com> → 创建 → 即时云端流 → 跳过，然后：

1. **触发器**：Request → *When an HTTP request is received*
   - Who can trigger the flow：**Anyone**
   - Request Body JSON Schema：用 *Use sample payload* 粘贴
     `{"key":"x","to":"a@b.com","cc":"","bcc":"","subject":"s","body":"<p>b</p>"}`
2. **Office 365 Outlook → Send an email (V2)**
   - To / Subject：动态内容 `to` / `subject`
   - Body：先点 `</>` 切到代码视图，清空，再插入动态内容 `body`
   - 高级参数 CC / BCC：齿轮 → *Use dynamic content*，插入 `cc` / `bcc`
3. **Request → Response**：Status Code `200`，Body `sent`
4. 保存后，在触发器里复制 **HTTP URL**，粘贴到插件「发送设置 → Power Automate → 流程网址」。

发信步骤失败时，流程不会走到 Response，插件会收到 HTTP 502 和错误信息。

## 注意

- 流程网址里带 `sig=` 密钥，**谁拿到都能用你的邮箱发信**。泄露了就删掉流程里的触发器重新建一个，网址会变。
- 发送不可撤回。插件在 Power Automate 模式下每次发送前会弹窗确认；第一次请先用「发送测试给我」。
- 示例名单（Sample data）里的地址是虚构的，不要用它做正式发送测试。
