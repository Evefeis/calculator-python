; ============================================================================
; Tauri NSIS 安装器钩子（v2.3.8）
;
; 为什么需要：
;   安装器只会卸载**自己登记过的**文件（rd-toolbox.exe / engine.exe 等）。
;   `engine.log` 是运行期由 Rust 侧 stderr 排水线程创建的，不登记在册，
;   不显式删掉就会留下一个「非空目录」——用户看着像是没卸干净。
;
; 注意：
;   用户配置（%APPDATA%\com.pylon.rdtoolbox\ 下的 window.json 与各工具设置）
;   **有意保留**。重装后窗口位置、上次用的目录都还在，这是期望行为；
;   真要清干净请手工删那个目录。安装目录里的东西一律清空。
;
; 钩子宏名是 Tauri 约定的，不能改名（NSIS_HOOK_PREUNINSTALL 等）。
; ============================================================================

!macro NSIS_HOOK_PREUNINSTALL
  ; 引擎日志（可能被日志写线程临时占用，先试删两次）
  Delete "$INSTDIR\engine.log"
  Sleep 200
  Delete "$INSTDIR\engine.log"

  ; 万一以后有别的运行期产物，一并兜住
  Delete "$INSTDIR\*.log"
  Delete "$INSTDIR\*.tmp"
!macroend
