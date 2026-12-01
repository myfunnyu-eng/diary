# 🏫 스마트 학급경영 — 내 앱으로 설치하기 (설치 안내서)

시간표·진도·알림장·학생 관찰·출결·예산·할 일·구글 캘린더 연동을 한 화면에서 쓰는 교사용 웹앱이에요.

이 안내서를 따라 하면 **완전히 내 것인 앱**이 생겨요.

- 앱 주소: `https://내아이디.github.io/diary/`
- 데이터: **내 Firebase**에만 저장돼요. 원래 만든 사람도 볼 수 없어요.
- 수정: 내 GitHub에 있으니 내가(또는 내 Claude가) 마음대로 고칠 수 있어요.

> 준비물: 구글 계정, GitHub 계정(무료), PC 크롬 브라우저. 처음 한 번만 하면 되고 30분쯤 걸려요.
> 전부 무료 범위에서 쓸 수 있어요.

---

## 1단계. GitHub에 내 복사본 만들기 (Fork)

1. https://github.com 에 로그인해요. 계정이 없으면 가입부터 해요.
2. 이 저장소 페이지 오른쪽 위의 **Fork** 버튼을 눌러요.
3. **Create fork**를 누르면 `내아이디/diary` 저장소가 생겨요.

## 2단계. Firebase 프로젝트 만들기

1. https://console.firebase.google.com 에 구글 계정으로 들어가요.
2. **프로젝트 만들기**를 눌러 이름을 정해요(예: `my-diary`). Google 애널리틱스는 꺼도 돼요.
3. 프로젝트가 만들어지면 다음 세 가지를 설정해요.

### 2-1. 구글 로그인 켜기
- 왼쪽 메뉴 **빌드 → Authentication → 시작하기**를 눌러요.
- **로그인 방법** 탭에서 **Google**을 고르고 **사용 설정**을 켜요. 지원 이메일은 내 이메일로 하고 **저장**해요.

### 2-2. 데이터베이스(Firestore) 만들기
- 왼쪽 메뉴 **빌드 → Firestore Database → 데이터베이스 만들기**를 눌러요.
- 위치는 **asia-northeast3 (서울)**을 추천해요. 위치는 나중에 바꿀 수 없어요.
- **프로덕션 모드**로 시작해요.

### 2-3. 보안 규칙 넣기 (아주 중요)
- Firestore Database → **규칙** 탭의 내용을 모두 지우고 아래를 붙여 넣어요.
- `내이메일@gmail.com` 자리를 **내 구글 이메일(소문자)**로 바꿔요.
- **게시**를 눌러요.

```
rules_version = '2';
service cloud.firestore {
  match /databases/{database}/documents {
    // 내 계정만 내 자료를 읽고 쓸 수 있어요
    match /users/{uid}/{document=**} {
      allow read, write: if request.auth != null
        && request.auth.uid == uid
        && request.auth.token.email_verified == true
        && request.auth.token.email == '내이메일@gmail.com';
    }
  }
}
```

### 2-4. 웹 앱 등록하고 설정값 복사하기
- 왼쪽 위 **톱니바퀴(⚙️) → 프로젝트 설정**으로 가요.
- 아래쪽 **내 앱**에서 **웹(`</>`) 아이콘**을 눌러요. 앱 닉네임을 아무거나 넣고 **앱 등록**을 눌러요. Hosting 체크는 하지 않아요.
- 화면에 나오는 `firebaseConfig = { apiKey: ..., ... }` 값을 메모장에 복사해 두어요.

## 3단계. `config.js`에 내 설정값 넣기

1. GitHub의 `내아이디/diary` 저장소에서 `config.js` 파일을 누르고, 오른쪽 위 **연필(✏️) 아이콘**을 눌러요.
2. `firebase: { ... }` 안의 6개 값을 2-4에서 복사한 **내 값으로 모두 바꿔요.**
   ```js
   firebase: {
     apiKey: "내 apiKey",
     authDomain: "내프로젝트.firebaseapp.com",
     projectId: "내프로젝트",
     storageBucket: "내프로젝트.firebasestorage.app",
     messagingSenderId: "숫자",
     appId: "1:숫자:web:..."
   },
   ownerEmail: ""
   ```
3. 원하면 `ownerEmail`에 내 이메일을 적어도 돼요. 그러면 다른 계정은 화면에서 바로 막혀요.
   다만 이 파일은 공개되므로, 이메일이 보이는 게 싫으면 `""`로 두세요. 실제로 막는 건 2-3의 보안 규칙이에요.
4. 아래 **Commit changes**를 눌러 저장해요.

> Firebase 웹 설정값은 원래 공개용이라 GitHub에 올라가도 괜찮아요. 내 데이터는 보안 규칙이 지켜요.

## 4단계. 앱 주소 열기 (GitHub Pages)

1. `내아이디/diary` 저장소에서 **Settings → Pages**로 가요.
2. **Source**는 `Deploy from a branch`로 두고, Branch는 `main` / `/ (root)`를 골라 **Save**를 눌러요.
3. 1~2분 뒤 위쪽에 `https://내아이디.github.io/diary/` 주소가 나와요.

## 5단계. 내 앱 주소를 Firebase에 허락하기

- Firebase 콘솔 **Authentication → 설정 → 승인된 도메인 → 도메인 추가**를 눌러요.
- `내아이디.github.io`를 추가해요. `https://`나 `/diary`는 빼고 적어요.

## 6단계. 구글 캘린더 연동 켜기

앱은 일정 연동과 공휴일 표시에 구글 캘린더를 써요.

1. https://console.cloud.google.com 에 같은 구글 계정으로 들어가요.
2. 위쪽 프로젝트 선택에서 **2단계에서 만든 Firebase 프로젝트**를 골라요. 같은 이름으로 자동으로 생겨 있어요.
3. **API 및 서비스 → 라이브러리**에서 `Google Calendar API`를 검색하고 **사용**을 눌러요.
4. **Google 인증 플랫폼(OAuth 동의 화면) → 대상(Audience)**으로 가요.
   게시 상태가 **테스트**라면 **테스트 사용자**에 **내 구글 이메일**을 추가해요.
   이걸 안 하면 로그인할 때 "액세스 차단됨"이 뜰 수 있어요.

## 7단계. 처음 로그인하기

1. 크롬에서 `https://내아이디.github.io/diary/`를 열어요.
2. **Google 계정으로 로그인**을 눌러요. 권한 화면에서 **캘린더 권한에 체크**하고 계속해요.
   - "Google에서 확인하지 않은 앱"이라고 나오면, 내가 만든 앱이니 **고급 → (프로젝트 이름)(으)로 이동**을 눌러도 돼요.
3. 카카오톡 같은 앱 안의 브라우저에서는 구글 로그인이 안 돼요. 꼭 크롬이나 사파리로 열어요.
4. AI 기능(학습계획 이미지 분석, 생기부 문구 등)을 쓰려면, 앱 설정 화면에 **내 Gemini API 키**를 넣어요.
   키는 https://aistudio.google.com/apikey 에서 무료로 만들 수 있어요. OpenAI 키(`sk-...`)도 돼요.

---

## 자주 나오는 문제

| 화면에 나온 말 | 해결 방법 |
|---|---|
| 설정이 아직 끝나지 않았습니다 | 3단계 `config.js` 값을 다시 확인해요 |
| 승인된 도메인에 … 을 추가해 주세요 | 5단계를 해요 |
| 로그인 방법에서 Google 을 사용 설정해 주세요 | 2-1단계를 해요 |
| 저장소 접근이 거부되었습니다 | 2-3 보안 규칙의 이메일이 로그인한 계정과 같은지 확인하고 **게시**를 눌렀는지 확인해요 |
| Google Calendar API 를 [사용 설정]해 주세요 | 6단계 3번을 해요 |
| 액세스 차단됨 / 로그인 창이 닫힘 | 6단계 4번(테스트 사용자 추가)을 해요 |

## 내 앱 고치기 (Claude에게 맡기기)

Claude Code(Claude 데스크톱 앱의 Code 탭)에서 이렇게 말하면 Claude가 고치고 배포까지 해 줘요.

> `github.com/내아이디/diary` 앱에서 ○○을 이렇게 바꿔 줘. 고친 다음 main에 올려서 배포해 줘.

- 처음 한 번은 GitHub 로그인 창이 뜨니 직접 로그인해 주세요.
- 고친 내용은 1~2분 뒤 내 앱 주소에 반영돼요.
- 원래 저장소에 새 기능이 생기면, 내 저장소 페이지의 **Sync fork** 버튼으로 가져올 수 있어요.
  이때 `config.js`는 내 값이 유지되는지 꼭 확인하세요.
