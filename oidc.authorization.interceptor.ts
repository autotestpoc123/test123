从资深 Angular 前端工程师和 Code Reviewer 的角度，我认为你的修改方向整体合理，但 **M‑2 存在一个可能重新引入灰色头像问题的逻辑缺陷，H‑2 和 L‑1 还有进一步完善的空间。**

我已经将你提供的方案与当前工作区实际代码进行了对照，并通过模拟 HTTP 请求、真实头像组件和 ChromeHeadless 回归测试验证。

## 一、总体评审结论

| 编号 | 修改内容 | 评审结论 | 建议 |
|---|---|---|---|
| H‑2 | 为 256px 大头像预留一个并发槽位 | ✅ 合理 | 采纳，补充性能优化 |
| H‑3 | 403 从一小时缓存调整为 30 秒负缓存 | ✅ 合理 | 采纳，同步调整测试 |
| M‑2 | `invalidate()` 直接调用 `cancelQueued()` | ❌ 存在回归风险 | 必须调整 |
| L‑1 | 使用 `NgZone.runOutsideAngular()` | ⚠️ 部分完成 | 覆盖全部三个后台定时器 |
| 额外发现 | 构造函数新增 `NgZone` 参数 | ⚠️ 测试兼容性 | 更新手动实例化代码 |

建议评审结果为 **Approve with changes**。

---

## 二、H‑2 — 为大头像预留并发槽位

**评审结论：合理，建议采纳。**

[相关代码 user-photo.service.ts](C:/Users/lxzxc/workspace/ui/src/app/service/user-photo.service.ts:151)

### 1. 能够解决原有队列优先级的局限

原有实现虽然提高了 `size=256` 的排队优先级，但已经进入 `active` 状态的请求仍然占用并发槽位。

修改前后对比如下。

| 场景 | 修改前 | 修改后 |
|---|---|---|
| 4 个慢速 48px 请求 | 4 个 active | 3 个 active，1 个 queued |
| 此时打开 Alice Profile | 256 等待 | 256 立即派发 |
| 3 个 48px 加 1 个 256px | 4 个 active | 4 个 active |
| 4 个不同用户的 256px | 允许 | 允许 |
| 纯 Org Tree 最大并发 | 4 | 3 |

修改后的调度模型符合预期。

```text
MAX_CONCURRENT_PHOTO_REQUESTS = 4

Slot 1    48px    Active
Slot 2    48px    Active
Slot 3    48px    Active
Slot 4    256px   Available for Profile
```

对于之前提到的 Alice Office 网络响应较慢、快速切换 Profile 的场景，这项修改具有实际价值。

### 2. 建议修正对预留槽位的理解

你的注释中提到：

```typescript
// Reserve 1 slot so active/slow 48px org-tree thumbnails
// can never starve a 256px profile photo.
```

这个保证对于纯缩略图阻塞场景成立。但仍然存在以下情况。

```text
Slot 1    48px          Pending
Slot 2    48px          Pending
Slot 3    48px          Pending
Slot 4    Alice:256     Pending

用户切换到 Bob Profile
          ↓
Bob:256 仍然需要等待
```

因此，原来的 **15 秒 HTTP timeout 和 20 秒 RxJS watchdog 必须继续保留**，共同保证队列能够恢复。

### 3. 建议调整变量命名

你的代码使用：

```typescript
const isThumbnail = size !== 256;
```

当前服务支持三种请求。

| size | 实际用途 | `isThumbnail` |
|---|---|---|
| 48 | 缩略图 | true |
| 256 | Profile 大头像 | false |
| undefined | 原始照片 | true |

无尺寸原图也受三并发限制，建议使用当前工作区已经采用的命名。

```typescript
const MAX_CONCURRENT_NON_PROFILE_REQUESTS =
  MAX_CONCURRENT_PHOTO_REQUESTS - 1;

private activeNonProfileRequests = 0;
```

这样能够准确表达实际调度策略。

### 4. 额外的性能优化

当三个普通请求槽位已经占满时，每新增一个缩略图订阅，你提供的实现仍然会执行：

```typescript
this.queue.findIndex(entry => entry.size === 256);
```

在大量 Org Tree 节点同时进入预加载范围时，会产生重复的队列扫描。

本地模拟结果如下。

| 额外入队的缩略图数量 | 原提案的优先级条件检查次数 | 优化后 |
|---|---:|---:|
| 10 | 55 | 0 |
| 50 | 1,275 | 0 |
| 100 | 5,050 | 0 |

当前工作区已在订阅入口增加判断。

```typescript
if (
  size === 256 ||
  this.activeNonProfileRequests < MAX_CONCURRENT_NON_PROFILE_REQUESTS
) {
  this.drainQueue();
} else {
  this.updateQueueWaitTimer();
}
```

这样可以避免无效扫描，同时保留队列等待时间诊断。

[查看订阅入口优化](C:/Users/lxzxc/workspace/ui/src/app/service/user-photo.service.ts:129)

---

## 三、H‑3 — 将 403 调整为 30 秒负缓存

**评审结论：合理，建议采纳。**

[相关代码 user-photo.service.ts](C:/Users/lxzxc/workspace/ui/src/app/service/user-photo.service.ts:260)

### 1. HTTP 状态码分类更加合理

建议维持以下缓存策略。

| HTTP 状态 | 含义 | 缓存时间 | 告警 |
|---|---|---:|---|
| 200 JPEG | 正常照片 | 1 小时 | 否 |
| 204 | 无照片 | 1 小时 | 否 |
| 404 | 资源不存在 | 1 小时 | 否 |
| 401 | 身份认证失败 | 30 秒 | 是 |
| 403 | 拒绝访问 | 30 秒 | 是 |
| 500 / 502 / 503 | 服务异常 | 30 秒 | 是 |
| 0 | 网络异常 | 30 秒 | 是 |
| Timeout | 请求超时 | 30 秒 | 是 |

403 可能来自权限控制、认证状态或上游网关。仅凭状态码无法确认 OIDC Token 续期是根因。

缩短缓存时间可以降低暂时性访问失败的影响。

### 2. 需要明确 30 秒后的行为

我使用虚拟时间验证了实际执行过程。

| 时间 | 操作 | 实际结果 |
|---|---|---|
| 0 秒 | 首次请求 Alice:256，返回 403 | 显示默认人形，记录告警 |
| 10 秒 | 再次订阅 | 返回缓存的 null |
| 29.999 秒 | 再次订阅 | 返回缓存的 null |
| 30 秒 | 负缓存到期 | 清理缓存 |
| 30 秒后 | 再次订阅 | 发送新的 HTTP 请求 |

**30 秒后允许重新请求，页面上已经显示的默认人形不会自动刷新。**

这一点与现有照片服务的按需加载架构一致。

### 3. 对本次原始 Bug 的关联程度

结合用户最初反馈的表现：

- 一直显示灰色空圆。
- 后端 API 没有新的 `size=256` 请求。
- 新开 Tab 可以恢复。

H‑3 更有利于解决默认人形长期无法恢复的问题。持续灰色占位仍应优先排查请求排队、未完成的共享请求以及订阅生命周期。

---

## 四、M‑2 — `invalidate()` 清理 queued 请求

**评审结论：原提案存在确定的逻辑缺陷，建议修改后采纳。**

**Severity：Medium**

位置：

- [user-photo.service.ts — cancelQueued](C:/Users/lxzxc/workspace/ui/src/app/service/user-photo.service.ts:139)
- [user-photo.service.ts — invalidate](C:/Users/lxzxc/workspace/ui/src/app/service/user-photo.service.ts:329)
- [user-avatar.component.ts — load](C:/Users/lxzxc/workspace/ui/src/app/components/common/user-avatar/user-avatar.component.ts:101)

### 1. 问题出现在这段代码

```typescript
if (entry.state === 'queued') {
  this.cancelQueued(entry);
  return;
}
```

现有 `cancelQueued()` 内部包含：

```typescript
entry.pending = false;
entry.state = 'complete';
entry.result.complete();
this.retire(entry);
```

而 `UserAvatarComponent` 的订阅逻辑是：

```typescript
.subscribe({
  next: (url) => {
    this.updatePhoto(url);
  },
  error: () => {
    this.updatePhoto(null);
  },
});
```

组件只在收到 `next` 或 `error` 时更新 `loaded` 状态。

如果直接执行 `complete()`，仍在页面上的消费者无法获得任何结果。

### 2. 实际复现场景

```text
Alice Profile 正在等待 256px 请求
                ↓
entry.state = 'queued'
loaded = false
                ↓
调用 invalidate('alice', 256)
                ↓
cancelQueued(entry)
                ↓
entry.result.complete()
                ↓
组件没有收到 next 或 error
                ↓
loaded 持续为 false
                ↓
一直显示灰色空圆
```

我刚刚重新使用实际组件做了对照验证。

| 验证项目 | 你的原提案 | 当前工作区实现 |
|---|---|---|
| Alice HTTP 请求次数 | 1 | 1 |
| 旧组件 `loaded` | false | true |
| 新组件 `loaded` | true | true |
| 两个组件共享 URL | 否 | 是 |
| 旧组件灰色占位恢复 | 失败 | 成功 |

当前业务代码尚未主动调用 `invalidate()`，因此这是一个可以稳定复现的潜在回归风险。

### 3. 推荐实现

当前工作区采用了以下处理逻辑。

```typescript
keys.forEach((key) => {
  const entry =
    this.cache.get(key) ?? this.inflight.get(key);

  if (!entry) return;

  this.cache.delete(key);

  // Keep queued work shared until dispatch or cancellation.
  if (
    entry.state !== 'queued' &&
    this.inflight.get(key) === entry
  ) {
    this.inflight.delete(key);
  }

  this.retire(entry);
});
```

对应的生命周期如下。

| Entry 状态 | invalidate 后的处理 |
|---|---|
| queued，有消费者 | 保留共享队列和 inflight |
| queued，最后一个消费者退订 | 自动调用 cancelQueued |
| active | 移除缓存索引，允许重新请求 |
| complete | 移除缓存，按照引用计数释放 URL |

这个方案同时解决重复 HTTP 请求、已有消费者丢失结果以及旧 Blob URL 生命周期问题。

---

## 五、L‑1 — 使用 NgZone 优化后台定时器

**评审结论：方向正确，建议完整覆盖。**

你增加的两次检查都应该保留。

```typescript
if (this.cache.get(key) === entry) {
  // 创建定时器
}
```

| 检查位置 | 作用 |
|---|---|
| 创建定时器之前 | 避免为已经被 LRU 淘汰的条目创建无效任务 |
| 定时器执行时 | 避免旧定时器删除同 key 的新缓存 |

### 1. 需要覆盖全部三个定时器

| Timer | 延迟 | 用途 | 建议 |
|---|---:|---|---|
| `queueWaitTimer` | 5 秒 | 队列等待诊断 | Zone 外 |
| `negativeTimer` | 30 秒 | 负缓存清理 | Zone 外 |
| `revokeTimer` | 5 秒 | 回收 Blob URL | Zone 外 |

项目启用了 `provideZoneChangeDetection()`。这些定时器的回调只处理内部资源和诊断信息，适合使用 `runOutsideAngular()`。

建议统一封装，当前工作区已经采用该实现。

```typescript
private setTimerOutsideAngular(
  callback: () => void,
  delayMs: number
): ReturnType<typeof setTimeout> {
  return this.ngZone.runOutsideAngular(
    () => setTimeout(callback, delayMs)
  );
}
```

[查看定时器实现](C:/Users/lxzxc/workspace/ui/src/app/service/user-photo.service.ts:180)

这项优化符合 Angular 的执行机制。实际减少多少 Change Detection 开销仍需性能分析数据确认。[Angular NgZone 官方文档](https://angular.dev/api/core/NgZone#runOutsideAngular)

### 2. 构造函数兼容性

新增 `NgZone` 后，原有手动创建服务的测试需要同步调整。

```typescript
service = new UserPhotoService(
  TestBed.inject(HttpClient),
  TestBed.inject(DomSanitizer),
  TestBed.inject(NgZone)
);
```

否则会出现 `TS2554: Expected 3 arguments, but got 2`。

当前工作区已经处理了这一处。[对应测试代码](C:/Users/lxzxc/workspace/ui/src/app/service/user-photo.service.spec.ts:216)

---

## 六、回归测试及自审查结果

上一轮已经将调整后的实现写入本地工作区。本轮重新对照了你的原始提案，并再次执行了头像相关测试。

| 验证项目 | 结果 |
|---|---|
| 修改前头像测试基线 | 91/91 通过 |
| 新增回归断言在旧实现上执行 | 7 个失败，符合预期 |
| 修改后 ChromeHeadless 测试 | **93/93 通过** |
| 3 个慢速缩略图下立即派发 256 | 通过 |
| 总并发上限为 4 | 通过 |
| Watchdog 超时释放槽位 | 通过 |
| 403 在 30 秒后允许重新请求 | 通过 |
| queued invalidate 共享订阅 | 通过 |
| 三个定时器在 Angular Zone 外运行 | 通过 |
| LRU 淘汰后避免创建无效负缓存定时器 | 通过 |
| 全量测试及生产构建 | 受已有群组导出依赖缺失阻塞 |

全量测试在头像修改前已经存在 `group-members-export.service.ts` 缺失造成的编译错误。因此头像测试使用了独立测试配置执行。目前无法确认整个项目的构建通过。

## 七、最终建议

**从解决本次大头像不显示 Bug 的角度，建议按照以下优先级保留修改。**

| 优先级 | 修改项 | 决策 |
|---|---|---|
| P0 | H‑2 预留 256px 请求槽位 | 保留 |
| P0 | 15 秒 HTTP timeout 和 20 秒 watchdog | 保留 |
| P0 | 之前的 beforeunload 修复 | 保留 |
| P1 | H‑3 403 短负缓存 | 保留 |
| P1 | M‑2 保护 queued 共享消费者 | 采用调整后的实现 |
| P2 | L‑1 三个定时器移出 Angular Zone | 保留 |

本次自审查未发现调整后的头像实现存在新的阻断性缺陷。**最重要的是避免将你原提案中无条件执行 `cancelQueued(entry)` 的逻辑重新合入，否则可能再次产生用户最初报告的灰色空圆现象。**
