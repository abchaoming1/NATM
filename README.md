# NATM

[渠道经营看板](https://abchaoming1.github.io/NATM/) · GitHub Pages · `main` 根目录

## 使用

- 左侧切换全部渠道、NFM、RCW、Abt、BSM。首页的指标切换联动趋势、SKU 排名和渠道对比表。点击型号查看单品明细。
- 销售页面共用截止月和统计口径。四渠道对比、年度 SKU 占比、上市与提需始终保留跨渠道视角。促销按活动起止日期筛选。
- 待办、完成历史、已删除任务、样机和 POP 计划保存在当前浏览器的站点存储中，不会回写 Google Sheets，也不会跨设备同步。

## 数据

- 浏览器按工作表 gid 导出 A:F，不使用会过滤隐藏行的可视化查询。各表须有 Year、Month、SKU 或 Specific SKU、Total Quantity Sold 和 Total Sales。不要在仓库中提交原始导出文件或凭据。
- 销售指标表示渠道进货（Sell-in），不代表终端售出。默认包含退货、物料、空白 SKU 和调整行。「仅商品」依据基础 SKU（一个英文字母和三位数字）过滤，数字编码不会自动认定为耳机。筛选同时作用于同比基期，年度目标保持不变。
- 2026 年累计与 2025 年同期均从一月算至指定月份。无记录的月份区别于明确的零值，单店月均使用期间自然月数和在售门店数。完整产品结构默认只看 2026 年商品，另可切换回 2025 年 9 月起的区间。
- 任何销售表读取失败时不将部分渠道合并为总量。刷新失败时优先保留本次打开页面后最近一次成功获取的四渠道数据。

## 维护

静态站点，无需构建。用本地 HTTP 服务预览 `index.html`。页面结构、图表和业务逻辑分别位于 `index.html`、`app.js`，价格表在 `pricing-data.js`，样式依次加载 `components.css` 和 `dashboard.css`。

运行回归测试：

```sh
node --test tests/period.test.js tests/annual-sku-share.test.js tests/sku-share.test.js
```
