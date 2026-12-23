# 界面实现参考

参考项目：[FlClash](https://github.com/chen08209/FlClash)，核对版本：
`8d4f9744948751f1273fe871e1d05276fac09b0e`。

本工具箱保留 Tauri / HTML / CSS 界面与 Python 业务引擎。下列交互依据参考项目源码进行适配，而非仅依据截图估计。没有直接并入 Flutter 源文件、图标素材或 GLSL 着色器。

| 项目 | 核对文件 | 本地对应 |
| --- | --- | --- |
| 侧栏反馈 | `lib/ui/sidebar.dart`：悬停 4%、按压 6%、选中 8%，展开 250ms | `ui/app.css` 的状态层及侧栏动画 |
| 色点 | `lib/views/theme.dart`：44px 点击区、32px 色点、2.5px 选中环、200ms 过渡 | 主题色按钮与吸色徽标 |
| 玻璃范围 | `lib/ui/liquid_glass.dart` 的作用域及 regular/pill 样式 | 内容卡片保持实底，返回键、工具按钮和浮动运行栏采用玻璃材质 |
| 玻璃反馈 | `lib/ui/liquid_glass.dart`：120ms 进入、360ms 退出，约 0.67px 细边 | 控件高光、边缘与按压反馈 |
| 图形渲染 | `shaders/liquid_glass.frag`：背景采样、折射、色散、亮边 | 当前 WebView 用 CSS 背景模糊、饱和度及分层高光适配；尚未实现原项目的像素级折射与色散，不能视为同一着色器效果 |

原参考项目许可证为 GPL-3.0。若后续直接引入其代码或资产，应保留相应许可和来源说明，并核对发布要求。本次的工具箱业务功能未引入参考项目的代理功能。
