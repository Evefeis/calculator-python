fn main() {
    // 图标 / 版本信息由 tauri-build 的 tauri-winres 步骤嵌入
    //
    // ★ 显式声明前端目录的依赖：`frontendDist = "../ui"` 的内容是**编译期内嵌**
    //   进 exe 的，ui/ 里改了文件（哪怕只改一个 CSS 值）就必须重编，否则跑起来
    //   还是旧界面。tauri-build 一般会自己 emit 这条，这里再写一遍兜底 ——
    //   「改了没生效」和「代码写错了」在现象上完全一样，不值得靠猜。
    println!("cargo:rerun-if-changed=../ui");
    println!("cargo:rerun-if-changed=tauri.conf.json");
    println!("cargo:rerun-if-changed=installer.nsh");

    tauri_build::build();
}
