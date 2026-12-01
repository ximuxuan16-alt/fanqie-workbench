# 番茄漫画工作台 · GitHub Pages 版

基于原站正在使用的 V16（源码提交 `0d1597bc0b574d743fb79b3c40a2bd79d0ae10e1`）迁移，保留原有界面与半自动功能。无 ChatGPT 登录依赖、无外部字体或 CDN 脚本依赖；依赖随网页一起打包。

## 发布

仓库 Settings → Pages → Source 选择 **Deploy from a branch**，分支选择 `main`，目录选择 `/docs`。已构建网页随源码一并保存，GitHub 自动发布 `docs` 目录；最终网址以部署结果为准。

更新后运行 `npm run prepare:pages`，将源码和 `docs` 一并提交。无需在 GitHub 保存 API 密钥或其他发布凭证。

`dist` 是已构建静态网页，可直接交给支持静态文件的托管服务。不要将 `node_modules` 上传到仓库。

## 本地开发

使用 Node.js 24：`npm ci --ignore-scripts`，然后 `npm run dev`。构建：`npm run build`。

## 数据与边界

- Excel、ZIP、图片在浏览器中读取；当前没有连接文本或图片生成 API。
- 原站与新站域名不同，IndexedDB 资产及 localStorage 别名不会自动迁移。请保留原始 Excel、图片并在新站重新导入；别名需重新确认。
- 工作台不提供多人实时同步，不应把浏览器存储当作唯一备份。
- GitHub Pages 的国内连通性需由使用者实际测试，不能承诺任何网络都可访问。
- 请勿在仓库中放入客户原文、人物图片、个人数据或 API 密钥。本包仅包含程序和原有示例文字。

## 验证

已执行 TypeScript 类型检查和生产构建。正式切换前应在新网址测试资产导入、分镜导入、逐格与批量修改、任务包复制及文件导出。
