# 软件与系统安全 实验2A：基于栈溢出的 ROP 利用（Linux）

- 姓名：付博宇　学号：202628013229162
- 课程：软件与系统安全　（UCAS / 刘鹏老师）

## 题目与完成情况

| 题目 | 类型 | 防护绕过 | 结果 |
|------|------|----------|------|
| ret2text | 32 位栈溢出 | 复用代码段 system("/bin/sh") | ✅ |
| ret2shellcode | 32 位栈溢出 | 栈可执行，注入 shellcode | ✅ |
| ret2syscall | 32 位静态栈溢出 | ROP 拼 execve 系统调用 | ✅ |
| ret2libc1 | 32 位 ret2libc | ret 到 system@plt | ✅ |
| ret2libc2 | 32 位 ret2libc | 写入 bss 再 system | ✅ |
| ret2libc3 | 32 位 ret2libc | 泄露 libc 基址 + 二次调用 | ✅ |
| level5 | 64 位 ret2__libc_csu_init | 万能 gadget + leak | ✅ |

## 目录结构

```
exploits/            7 个 exploit 脚本（01~07）
report/              报告生成脚本与 docx/pdf
logs/                真实运行日志
input/               题目二进制与 libc（课程提供）
static-inventory.json  静态检查结果
实验准备与静态检查.txt  环境与静态检查记录
```

## 复现

```bash
# 依赖
sudo apt install -y python3-pip gdb gcc-multilib libc6-dev-i386
pip3 install --user pwntools ROPgadget

# 依次运行 7 个 exploit（均在 exploits/ 目录下）
cd exploits
python3 01_ret2text.py
python3 02_ret2shellcode.py
python3 03_ret2syscall.py
python3 04_ret2libc1.py
python3 05_ret2libc2.py
python3 06_ret2libc3.py
python3 07_level5.py
```

每个脚本执行成功都会输出 `PWNED_1000`（或 `PWNED_<pid>`）证明已获得 shell。

## 环境说明

- 虚拟机：Ubuntu 22.04.5 x86_64（glibc 2.35）
- 工具：GCC 11.4、GDB 12.1、Python 3.10、pwntools 4.15.1、ROPgadget 7.7
- 基础题（32 位）使用系统 glibc 2.35；level5（64 位）使用题目提供的 glibc 2.23 与配套加载器 `ld-2.23.so`
