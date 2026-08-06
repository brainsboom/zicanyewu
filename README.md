# 羊城支行不良贷款清收管理

## 数据记录原则

- `cases` 保存案件当前节点、导入时初始节点及常用查询字段。
- `case_field_values` 按 A-AQ 字段编码完整保存 Sheet2 原值。
- `case_node_states` 为每个案件显式保存所有节点状态：`unprocessed`、`processing`、`completed`。
- `case_path_events` 只追加实际操作路径，不根据导入状态补造历史。表上有触发器禁止修改和删除。
- `import_batches` 记录每次 Excel 导入文件、数量、操作人和时间。
- `field_definitions` 保存 Sheet2 第4行的字段定义。
- Sheet1 汇总不单独存表，由 `/api/summary` 根据数据库实时计算。

案件导入时，系统仅根据 AF“司法进程”设置 `initial_node_key` 和
`current_node_key`，不会推断案件此前经过了哪些节点。首次人工推进后，
系统从当前节点开始记录 `from_node_key`、`to_node_key`、分支条件、操作人、
备注和时间。流程回环时会新增事件序号，因此每次经过同一节点都可以还原。

## Docker 部署

```bash
cd /opt/zichanbaoquan
chmod +x deploy.sh
./deploy.sh
```

脚本会先构建新镜像，再替换 `zichanbaoquan-web` 容器。数据库保存在
Docker 卷 `asset-recovery-data` 中，更新程序和重新构建镜像都不会删除
案件、操作路径、分配日志和还款计划。服务默认监听 `8001`。

更新前可查看实际卷名：

```bash
docker volume ls | grep asset-recovery
```

部署后检查：

```bash
docker ps
docker logs --tail 100 zichanbaoquan-web
curl -I http://127.0.0.1:8001
```

## 通过 GitHub 部署更新

建议使用 GitHub 私有仓库。代码仓库保存应用、数据库结构迁移和初始化样例，
服务器实时数据库保存在 Docker 卷中，不提交到 GitHub。

初始化样例由程序使用固定字段结构生成，不依赖或提交客户台账文件。上传 GitHub
前仍应检查 `上传模版.xlsx` 不包含真实客户数据。

首次部署：

```bash
sudo apt update
sudo apt install -y git
cd /opt
git clone git@github.com:YOUR_ACCOUNT/YOUR_REPOSITORY.git zichanbaoquan
cd /opt/zichanbaoquan
chmod +x deploy.sh server-update.sh
./deploy.sh
```

以后每次发布新版本，服务器只需执行：

```bash
cd /opt/zichanbaoquan
./server-update.sh
```

`server-update.sh` 会先使用 SQLite 在线备份接口把数据库备份到数据卷的
`/data/backups`，然后执行 `git pull --ff-only`、重建镜像和健康检查。
应用启动时会运行兼容数据库迁移；已有案件、分配关系、操作路径、修改日志
和还款计划不会被 GitHub 中的文件覆盖。

查看数据库备份：

```bash
docker exec zichanbaoquan-web ls -lh /data/backups
```

## 初始登录账号

| 身份 | 工号 | 初始密码 |
| --- | --- | --- |
| 支行 | BR001 | 123456 |
| 羊城支行 | YC001 | 123456 |
| 资产保全 | AB001 | 123456 |

正式部署前应修改初始密码，并通过 `SECRET_KEY` 环境变量设置随机会话密钥。
