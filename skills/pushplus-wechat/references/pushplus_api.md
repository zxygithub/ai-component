# Pushplus API 参考

## 接口

```text
POST http://www.pushplus.plus/send
Content-Type: application/x-www-form-urlencoded
```

## 参数

| 字段 | 类型 | 必填 | 说明 |
|------|------|------|------|
| token | string | 是 | 用户Token |
| title | string | 否 | 消息标题 |
| content | string | 是 | 消息内容 |
| template | string | 否 | html / txt / markdown / json，默认 html |
| topic | string | 否 | 一对多推送的 topic |

## 返回示例

```json
{
  "code": 200,
  "msg": "请求成功",
  "data": "uuid...",
  "count": null
}
```

## 官方文档

http://www.pushplus.plus/doc/guide/openapi.html
