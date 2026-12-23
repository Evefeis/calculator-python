<div align="center">
  <h1><sub><img src="docs/media/v2.4.1/app.png" width="42" alt="" /></sub> 研发采购工具箱</h1>
  <h3>从一份 BOM，查成本、交期和二供。</h3>
  <p>批量处理 Excel 工作簿，在本地核对明细，再按原目录导出结果。</p>
  <p>
    <a href="https://github.com/Evefeis/calculator-python/releases/download/v2.4.1-toolbox/RD-Toolbox-v2.4.1-windows-x64.zip"><img src="docs/media/v2.4.1/download.svg" height="36" alt="下载 Windows x64 免安装版" /></a>
    <a href="docs/media/v2.4.1/tour.gif"><img src="docs/media/v2.4.1/play.svg" height="36" alt="观看完整演示，2 分 22 秒" /></a>
    <a href="#快速上手"><img src="docs/media/v2.4.1/start.svg" height="36" alt="快速上手" /></a>
  </p>
  <p><strong>v2.4.1</strong>　·　ZIP 51.8 MB　·　无需安装 Python</p>
  <p>
    <a href="#功能演示">功能演示</a>　·
    <a href="REFERENCE.md#成本口径">核算口径</a>　·
    <a href="研发工具箱/v2.4.1/">源码</a>　·
    <a href="https://github.com/Evefeis/calculator-python/releases/tag/v2.4.1-toolbox">发布说明</a>　·
    <a href="REFERENCE.md">参考手册</a>
  </p>
</div>

## 功能演示

点击动图可放大查看。以下演示使用模拟订单和物料数据，文件选择步骤已简化。

<table>
  <tr>
    <td width="50%" valign="top">
      <a href="docs/media/v2.4.1/cost.gif"><img src="docs/media/v2.4.1/cost.gif" alt="成本核算操作演示" width="100%" /></a><br />
      <strong><a href="docs/media/v2.4.1/cost.gif">成本核算</a></strong>　<sub>00:13</sub><br />
      导入多层 BOM 和价格库，保留取价依据。无下级的 PCBA 单价格标红，提示复核。
    </td>
    <td width="50%" valign="top">
      <a href="docs/media/v2.4.1/second.gif"><img src="docs/media/v2.4.1/second.gif" alt="二供识别操作演示" width="100%" /></a><br />
      <strong><a href="docs/media/v2.4.1/second.gif">二供识别</a></strong>　<sub>00:21</sub><br />
      切换到多供覆盖率，查看结构件与硬件明细。示例中 6 个品类有 4 个满足条件，覆盖率为 66.67%。
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="docs/media/v2.4.1/library.gif"><img src="docs/media/v2.4.1/library.gif" alt="更新交期库操作演示" width="100%" /></a><br />
      <strong><a href="docs/media/v2.4.1/library.gif">更新交期库</a></strong>　<sub>00:10</sub><br />
      导入采购周期表，核对料号、供应商和周期列。更新后可查看历史记录和原表。
    </td>
    <td width="50%" valign="top">
      <a href="docs/media/v2.4.1/lead.gif"><img src="docs/media/v2.4.1/lead.gif" alt="匹配物料交期操作演示" width="100%" /></a><br />
      <strong><a href="docs/media/v2.4.1/lead.gif">匹配物料交期</a></strong>　<sub>00:19</sub><br />
      一次导入两份 BOM，逐行勾选工作表。遇到多个交期取最长值，缺项另存为清单。
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="docs/media/v2.4.1/fill.gif"><img src="docs/media/v2.4.1/fill.gif" alt="回填缺失交期操作演示" width="100%" /></a><br />
      <strong><a href="docs/media/v2.4.1/fill.gif">回填缺失交期</a></strong>　<sub>00:15</sub><br />
      选择旧结果和采购回复，按料号将连接器的 6 周交期补回两份 BOM，生成新表。
    </td>
    <td width="50%" valign="top">
      <a href="docs/media/v2.4.1/search.gif"><img src="docs/media/v2.4.1/search.gif" alt="预览与搜索操作演示" width="100%" /></a><br />
      <strong><a href="docs/media/v2.4.1/search.gif">预览与搜索</a></strong>　<sub>00:12</sub><br />
      放大结果，搜索“连接器”，切换到缺项清单，查看料号来自哪些文件和工作表。
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="docs/media/v2.4.1/rd.gif"><img src="docs/media/v2.4.1/rd.gif" alt="清洗采购订单操作演示" width="100%" /></a><br />
      <strong><a href="docs/media/v2.4.1/rd.gif">清洗采购订单</a></strong>　<sub>00:18</sub><br />
      合并多个工厂的订单，按业务日期筛选、排除已关闭行，再按供应商导出跟单表。
    </td>
    <td width="50%" valign="top">
      <a href="docs/media/v2.4.1/projects.gif"><img src="docs/media/v2.4.1/projects.gif" alt="项目管理操作演示" width="100%" /></a><br />
      <strong><a href="docs/media/v2.4.1/projects.gif">项目管理</a></strong>　<sub>00:09</sub><br />
      按产品线与研发阶段查找项目。收到采购回复后，把交期确认任务移到已完成。
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="docs/media/v2.4.1/study.gif"><img src="docs/media/v2.4.1/study.gif" alt="学习资料操作演示" width="100%" /></a><br />
      <strong><a href="docs/media/v2.4.1/study.gif">学习资料</a></strong>　<sub>00:09</sub><br />
      从工作台打开储能入门图解，通过目录查看设备原理和应用场景。演示节选自随附 PDF。
    </td>
    <td width="50%" valign="top">
      <a href="docs/media/v2.4.1/settings.gif"><img src="docs/media/v2.4.1/settings.gif" alt="主题设置操作演示" width="100%" /></a><br />
      <strong><a href="docs/media/v2.4.1/settings.gif">主题设置</a></strong>　<sub>00:11</sub><br />
      切换简洁浅色主题，选择强调色，回到成本核算页查看导航和操作按钮的效果。
    </td>
  </tr>
</table>

## 快速上手

1. **[下载 Windows x64 免安装包](https://github.com/Evefeis/calculator-python/releases/download/v2.4.1-toolbox/RD-Toolbox-v2.4.1-windows-x64.zip)**。在发布页手动下载时，请选择 `RD-Toolbox-v2.4.1-windows-x64.zip`。GitHub 自动生成的 Source code 仅含源码。
2. **完整解压**到有写入权限的新文件夹，双击 `研发采购工具箱-v2.4.1.exe`。保留同目录的 `engine-v241.exe`、品类映射表和 `resources` 文件夹。
3. **试跑一份 BOM**。选择工作表，按任务导入价格库、采购周期表或采购订单。先在独立目录核对输出，再批量处理其他文件。

> 运行需要 Microsoft Edge WebView2。升级时请保留旧目录中的个人配置和业务数据。

## 使用提示

| 场景 | 处理方式 |
| --- | --- |
| 核对多层用量 | 父项数量为 4、子项数量为 2 时，按 8 件计算。已累计的实际用量直接使用。带单位的数量如 `0.125kg` 取数字计算。 |
| 检查红色单价 | 重点复核没有下级的 PCBA，以及没有下级且实际取用委外价格的线束。|
| 切换二供口径 | 在「二供识别 → 输出设置」选择独供率或多供覆盖率。多供覆盖率按计入统计且判定为“是”的品类数除以计入统计的品类总数计算。|
| 批量导出 | 多选文件夹后可保留目录结构。同名文件可选择自动重命名、覆盖或跳过。|

## 文档与版本

[工具箱更新日志](研发工具箱/v2.4.1/CHANGELOG.md) · [核算与输出说明](REFERENCE.md#输出说明) · [独立脚本和开发说明](REFERENCE.md#开发与提交) · [历史版本](release/RELEASE_NOTES.md) · [全部下载](https://github.com/Evefeis/calculator-python/releases)
