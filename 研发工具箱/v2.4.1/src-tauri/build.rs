fn main() {
    println!("cargo:rerun-if-changed=native_preview.cs");
    let framework = std::path::PathBuf::from(std::env::var_os("WINDIR").expect("Windows directory"))
        .join("Microsoft.NET/Framework64/v4.0.30319/csc.exe");
    let output = std::path::PathBuf::from(std::env::var_os("OUT_DIR").unwrap()).join("native-preview.exe");
    let status = std::process::Command::new(framework)
        .args(["/nologo", "/target:winexe", "/platform:anycpu", "/optimize+",
            "/reference:System.Windows.Forms.dll", "/reference:System.Drawing.dll", "/reference:System.Web.Extensions.dll"])
        .arg(format!("/out:{}", output.display()))
        .arg("native_preview.cs").status().expect("compile native preview host");
    assert!(status.success(), "native preview host compilation failed");
    // 图标 / 版本信息由 tauri-build 的 tauri-winres 步骤嵌入
    //
    // ★ 显式声明前端目录的依赖：`frontendDist = "../ui"` 的内容是**编译期内嵌**
    //   进 exe 的，ui/ 里改了文件（哪怕只改一个 CSS 值）就必须重编，否则跑起来
    //   还是旧界面。tauri-build 一般会自己 emit 这条，这里再写一遍兜底 ——
    //   「改了没生效」和「代码写错了」在现象上完全一样，不值得靠猜。
    println!("cargo:rerun-if-changed=../ui");
    println!("cargo:rerun-if-changed=../resources/learning");
    println!("cargo:rerun-if-changed=tauri.conf.json");
    println!("cargo:rerun-if-changed=installer.nsh");

    tauri_build::build();
}
