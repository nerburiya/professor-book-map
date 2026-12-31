# 교수의 서재 도서 지도

교수가 쓴 인문·사회·교육·예체능 도서 415권을 주제로 이은 지식 그래프입니다.

**웹에서 보기: https://nerburiya.github.io/professor-book-map/**

전공을 고르면 그 전공의 교수, 책, 주제만 따로 볼 수 있습니다.

## 출처

「교수의 서재: 진로계열별 전공교수 도서」, 한백고 박유진, 2026. 12. 31.
도서 목록과 탐구 질문을 이 자료에서 가져왔고, 주제 분류는 AI가 제목과 키워드를 바탕으로 했습니다.

## 구조

`wiki/` 폴더에는 주제별 문서가 있습니다. 구조와 관리 방법은 [CLAUDE.md](CLAUDE.md)에 있습니다.

엑셀을 고친 뒤에는 이 폴더에 엑셀을 두고 다음을 실행하면 웹 자료가 갱신됩니다.

```
pip install openpyxl
python build.py
```

그래프는 [force-graph](https://github.com/vasturiano/force-graph)(MIT)로 그립니다.
