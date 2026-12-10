# SD-WAN Manager サービスユーザーの確認

設定済みのサービスユーザー一覧は、以下のファイルに記録されている（vshellで実行）。

```
cat /opt/web-app/etc/.vmanage_service_user.json
```

記録されているサービスとユーザー名：

| サービス | ユーザー名 |
|---|---|
| messaging_server | messaging-server |
| zookeeper | vmanage-zookeeper |
| olapdb | olapdb |
| elasticsearch | elasticsearch |
| sdavc | sdavc |
| neo4j | neo4j |
| upgrade-coordinator | viptela-reserved-uc |
| upgradecoordinator | viptela-reserved-uc |

- config-db（Neo4j）への接続ユーザーは `neo4j`
- パスワードは `$CRYPT_CLUSTER$` 形式で暗号化されて記録されているため、このファイルからは平文で読めない
