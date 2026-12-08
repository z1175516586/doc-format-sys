# 开发

## 后端运行环境
conda环境位置：C:\Users\wjx\.conda\envs\doc-format-sys

# 部署方式
本机是windows11系统，需要在构建服务器上构建打包成容器后，再放到部署服务器上运行。

## 构建服务器
这个是本地虚拟机，是可以联网的。
你可以通过ssh连接它，IP地址是192.168.163.128，账号是z1175516586，密码是z894256588

## 部署服务器
这个是内网服务器，不可以连接互联网，但是本机可以与之通信。
该服务器部署了完整的前后端代码。
你可以通过ssh连接它，IP地址是172.23.109.236，账号是user或者root，密码是Password@021

## windows前端服务器

目标 Windows 文件共享
这个服务器只部署前端，后端请求转发到部署服务器172.23.109.236的后端。
需要从本机读取、复制或修改目标 Windows 的文件时，使用 SMB 共享。

- 目标机为 `DESKTOP-0Q7OQGC`，局域网 IP 为 `172.23.92.18`。
- 共享路径为 `\\172.23.92.18\workfiles`，对应目标机的 `D:\`。
- 登录账号为 `DESKTOP-0Q7OQGC\dell`，共享权限为 `Change`。各目录的读写权限以目标机的 NTFS 设置为准。

先在本机 PowerShell 执行 `Get-ChildItem -LiteralPath '\\172.23.92.18\workfiles'`。能列出目录时，直接使用当前 Windows 会话。
如果需要重新认证，运行下面的命令，让用户在终端提示中输入目标机账号密码。登录后列出目录确认。

```powershell
$share = '\\172.23.92.18\workfiles'
net.exe use $share '*' '/user:DESKTOP-0Q7OQGC\dell'
Get-ChildItem -LiteralPath $share
```

在本机运行 PowerShell 文件命令时直接使用共享路径。目标机 D 盘根目录已验证可列出条目、创建文件、写入、读回及删除。
