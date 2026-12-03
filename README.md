# 多维表格协同任务管理

这个示例用一个 SpreadJS Workbook 管理任务、客户跟进和内容排期数据。表格、看板、日历、甘特和画册从同一组 DataManager 本地 JSON 数据生成，多个标签页通过同一个 room 协同编辑，并通过 Presence 查看在线成员。

## 运行环境

- Node.js 22 或更高版本，推荐 24 LTS。
- Chrome 或 Edge 的近期版本。
- SpreadJS 和协同组件使用 19.2.3；SQLite 驱动使用 `sqlite3 6.0.1`。
- 页面依赖由 npm 安装并打包。浏览器需能访问项目运行所需的字体 CDN，字体不可用时会回退到系统字体。

## 启动

在项目目录运行：

```sh
npm ci
npm start
```

打开 [http://localhost:5188/?room=multi-view-datamanager-v1](http://localhost:5188/?room=multi-view-datamanager-v1)，再在同一浏览器的另一个标签页打开相同地址。相同 `room` 加入同一协作文档，不同 `room` 使用独立工作区。可编辑用户首次打开新房间时会创建三张示例数据表。

旧版协同 room 使用事务表格式，无法直接作为本版本的 DataManager 数据工作区。升级后请使用一个新的 room 名称。房间数据保存在服务端配置的 SQLite 文件中。

需要从局域网其他设备访问时，可配置 `HOST=0.0.0.0` 后启动服务，并允许客户端访问运行服务的主机和端口。停止服务按 `Ctrl+C`。

开发或预览构建产物时可运行：

```sh
npm run build
npm run preview
```

协同功能需要 Node.js 服务，不能只把 `dist/` 部署为静态文件。

## 切换身份与在线成员

1. 在同一浏览器打开两个标签页，访问同一个地址，例如 [http://localhost:5188/?room=team-demo](http://localhost:5188/?room=team-demo)。每个标签页独立记住自己选的用户，刷新后仍使用该身份。
2. 在右上角的 **当前用户** 下拉框中，分别选择 **周北北（可编辑）** 和 **刘贝拉（只读）**。两个标签页都能看到房间内的在线头像。切换身份或关闭标签页后，其他页面的头像会更新。
3. 用周北北添加一条记录，在两页的记录详情中查看 **创建人**。新建记录会保存为周北北，之后切换身份也不会改变该记录的创建人。
4. 用刘贝拉切换数据表、切换视图并打开详情。刘贝拉可以看到其他成员提交的修改，编辑、拖动、删除和配置共享视图等写入操作由页面和服务端共同拦截。

林晓、周北北和黄泡泡为可编辑用户。新房间需要先由其中一位初始化，刘贝拉可以加入已有房间。下拉框中的身份和角色用于演示，接入业务系统时需替换为真实身份认证。

![同一房间内的两个在线用户](docs/images/collaboration-presence.png)

## 操作

1. 选择任务管理、客户跟进或内容排期，再选择表格、看板、日历、甘特或画册视图。
2. 在表格中编辑单元格或粘贴多格内容，也可以通过“添加记录”填写表单。
3. 拖动看板卡片修改分组字段；在日历中拖动记录修改日期；在甘特中拖动任务条调整日期。
4. 使用字段配置、筛选、分组、排序和视图设置管理业务结构。新增、复制和删除数据表也会进入协同工作区。
5. 使用撤销和重做恢复本机最近的编辑。收到其他成员的远端修改后，本机撤销栈会清空。

每个房间至少保留一张数据表，每张表至少保留一个视图。多人同时删除时，如果后一个提交会删空业务表或视图，页面会提示并回到服务器已保存的状态。

打开记录详情时，其他表或其他记录的更改会同步到页面，当前草稿仍可继续编辑。如果当前记录被修改、删除，或所在表的字段发生变化，页面会关闭详情并提示重新打开。

连接状态显示在页面左下角。等待“正在同步”变回“已连接协同服务”后，修改已收到服务端确认。

窗口宽度不超过 1000px 时使用紧凑布局。视图标签可横向滑动，字段配置、筛选、分组、排序、视图设置及撤销／重做位于“更多操作”面板中。日期字段在窄屏下可输入或选择有效日期。

## Workbook 与 DataManager

页面使用一个 Workbook。普通 Worksheet 上的 DataRange Provider 用同一份 DataManager 数据绘制五种业务视图。记录增删后，应用调用 `dataRange.range(new Range(...))` 按当前显示行数调整区域。

DataManager 通过建表时的 `data` 选项加载本地 JSON，数据源对应 `table.options.data`。`businessMetadata` 表保存成员、数据表、字段和视图属性；每张逻辑业务表对应一个 `businessRecords_<tableId>` 表保存记录属性。每个属性单独占一行，列结构为 `id` 和 `payload`。`id` 是稳定业务属性路径，例如 `['record', 'tableId', 'recordId', 'title']` 的 JSON 字符串；`payload` 是包含属性值或删除标记的 JSON。多选数组、筛选配置等对象作为一个属性整体写入。

同一记录的不同字段落在不同 DataManager 行，减少并发编辑不同字段时对同一行造成的冲突。每个数据源使用 `CellBindingSource(view)`，通过 `activeRecordIndex()` 定位属性行、`getValue()` 读取 `id` 和 `payload`、`setValue()` 更新已有行的 `payload`。新增属性行使用本地 View 的 `insertItem()` 和 `saveItem()`。这两个行方法基于 19.2.3 运行时，升级 SpreadJS 时需重新验证。删除的属性保留删除标记，避免并发编辑让已删除的记录重新出现。删除大量记录或数据表会使删除标记和协同快照逐步增长。

本地 DataManager JSON 数据可通过 SpreadJS 协同同步。远程 URL、函数处理器及 CSV/XML 数据源的数据集更新不在此同步模式内。右上角的在线头像通过 Presence 订阅同一房间其他用户的状态。

## SQLite 读取与写入

默认数据库文件为 `data/collaboration.db`。数据库不是按任务、客户或内容创建的业务 SQL 表；SpreadJS 协同服务使用 `js-collaboration-ot-sqlite` 保存协同文档。

| SQLite 表 | 保存内容 |
| --- | --- |
| `documents` | room 对应的文档 ID、协同类型、当前版本和快照版本等元数据。 |
| `operations` | 文档版本对应的序列化协同操作。DataManager 行的新增和属性值修改会形成 SpreadJS collaboration changeset，再由 OT 服务写入此表。 |
| `snapshot_fragments` | 协同文档快照片段。快照内包含 Workbook、DataManager 表结构及 `businessMetadata` 和 `businessRecords_*` 的本地 JSON 数据。 |

客户端打开页面后，协同服务从 SQLite 读取 room 对应的文档快照和快照之后的操作。客户端通过 `Workbook.collaboration.fromSnapshot()` 恢复 DataManager，再通过 `CellBindingSource(view).getValue()` 读取属性行。DataRange Provider 使用这些数据构造当前业务视图。

编辑时，页面先计算业务属性的变化。已有行通过 `CellBindingSource(view).setValue('payload', ...)` 写入更新，属性行的 `id` 保持稳定。新属性通过 DataManager 本地 View 写入。工作簿协同插件生成 DataManager changeset，客户端通过 `SharedDoc.submitOp()` 提交给服务端。SQLite 的 `operations` 记录这些增量操作，`snapshot_fragments` 保存恢复工作簿及其 DataManager 所需的快照。其他客户端收到 changeset 后更新自己的 DataManager 并重新生成视图。

服务端在 OT 转换后检查表和视图的删除操作，只有通过检查的操作才写入 SQLite。打开早期版本留下的异常 room 时，系统为没有视图的表补建默认表格，并保留表中的记录和字段。房间已经没有业务表时会创建一张空表，原表和已删除的数据需要从备份恢复。

因此，SQLite 文件中可直接看到的是 OT 文档元数据、操作和快照片段；业务值编码在 Workbook 快照或操作内容中，不会以 `tasks`、`customers`、`content` 这类独立 SQL 表保存。停止服务后备份整个 `data/` 目录；SQLite WAL 模式运行时也可能出现 `-wal` 和 `-shm` 文件。

环境变量可调整服务配置：

| 变量 | 默认值或用途 |
| --- | --- |
| `PORT` | `5188` |
| `HOST` | `127.0.0.1` |
| `DATABASE_PATH` | `data/collaboration.db`，相对于启动目录 |
| `SPREADJS_LICENSE` | SpreadJS 客户端授权 |
| `SPREADJS_SERVER_LICENSE` | 与部署机器匹配的协同服务端授权 |

可复制 `.env.example` 为 `.env`，填写授权后运行：

```sh
npm run build
node --env-file=.env server.js
```

`npm start` 不会自动读取 `.env`。许可证密钥不得提交到仓库。未配置授权时可在 localhost 评估，页面会显示评估水印。

## 主要源码

| 文件 | 用途 |
| --- | --- |
| `public/app.js` | DataRange Provider、五种视图、业务操作及页面状态。 |
| `public/model.js` | 示例数据、字段校验、视图投影和业务规则。 |
| `public/shared-model.js` | 业务属性差异、工作区恢复和撤销操作。 |
| `public/collaboration.js` | 单 Workbook 的 DataManager 属性表、CellBindingSource、协同 OT 文档和远端刷新和 Presence 状态。 |
| `public/demo-users.js` | 页面与服务端共用的示例成员和角色。 |
| `public/workspace-recovery.js` | 早期 DataManager 房间缺少数据表或视图时的恢复。 |
| `server.js` | 协同服务启动、SQLite 存储、只读写入拦截及表和视图的提交校验。 |
| `scripts/build.js` | 构建页面与 SpreadJS 依赖到 `dist/`。 |

已确认的 GitHub 仓库为 [GrapeCityXA/spreadjs-multi-view-table](https://github.com/GrapeCityXA/spreadjs-multi-view-table)。
