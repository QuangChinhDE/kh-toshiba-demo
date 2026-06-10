# Toshiba Excel AI Mapper

Webapp import Excel, AI mapping cot taxi, preview output va submit ticket sang Base API.

## Chay local bang npm

```bash
npm install
npm run dev -- --hostname 127.0.0.1 --port 3001
```

Mac dinh app mo tai:

```text
http://localhost:3001
```

## Cau hinh

Tao file `.env` tai root:

```env
APP_PORT=3001
url_api=https://service.base.com.vn/extapi/v1/ticket/create
edit_url_api=https://service.base.com.vn/extapi/v1/ticket/edit.custom.fields
access_token_v2=...
service_id=16143
block_id=16144
file_field_id=
ticket_link_base=https://service.base.vn/services/tickets
```

`edit_url_api` co the bo trong neu `url_api` la endpoint create chuan; app se tu suy ra endpoint edit va tu can domain theo `url_api`. Base API config, gom `access_token_v2`, doc tu `.env`. `file_field_id` co the bo trong; app se tu lay field `filebox` trong response create. Rieng OpenAI key/model nhap truc tiep tren giao dien khi AI Mapping.

## Ghi chu bao mat

- Khong commit file `.env`.
- Khong dat OpenAI key o bien `NEXT_PUBLIC_*`; key chi duoc gui toi server route noi bo khi bam AI Mapping.
- Neu VM mo public Internet, nen dat app sau firewall/VPN hoac reverse proxy co basic auth de tranh nguoi ngoai dung quota OpenAI.
- API co gioi han file 10 MB va rate limit nhe, nhung day khong thay the cho kiem soat truy cap o tang mang.
