/**
 * 医療職向けアンケート Googleフォーム自動生成スクリプト
 *
 * 使い方:
 *   1. https://script.google.com で新しいプロジェクトを作成し、このファイルの中身を貼り付ける
 *   2. 関数 createForm を選んで「実行」（初回のみ権限の承認が必要）
 *   3. 実行ログにフォームの編集URL・回答URL・集計スプレッドシートURLが出力される
 *
 * 設問を直したいときは QUESTIONS 配列を編集して、もう一度 createForm を実行する
 * （実行するたびに新しいフォームが作られる）。
 */

// ===== フォーム全体の設定 =====
const FORM_SETTINGS = {
  title: '医療職の働き方と交流に関するアンケート',
  description: 'ご協力ありがとうございます。所要時間は3分ほどです。',
  // 回答をスプレッドシートに自動で集計する
  createSpreadsheet: true,
  // Q9で「受け取らない」を選んだ人は Q10 を飛ばして送信へ進む
  skipContactIfDeclined: true,
};

const PRIVACY_NOTE =
  'いただいた連絡先は、結果レポートと交流会の案内にだけ使います。営業や勧誘には使いません。';

// ===== 設問定義 =====
// type:
//   'single'    … 単一選択（ラジオボタン）
//   'multiple'  … 複数選択（チェックボックス）。max で上限数を指定できる
//   'text'      … 自由記述（1行）
//   'paragraph' … 自由記述（複数行）
// required: false で任意、それ以外は必須
// other: true で「その他（自由入力）」欄を付ける
const QUESTIONS = [
  // --- Q1〜Q4 はここに追加 ---

  {
    title: 'Q5. 今いちばん関心があることは？（3つまで選択可）',
    type: 'multiple',
    max: 3,
    choices: [
      'キャリアや転職',
      '職場の人間関係',
      'スキルアップ・勉強会',
      '収入や働き方',
      '他職種とのつながり',
      'メンタルやセルフケア',
    ],
    other: true,
  },
  {
    title: 'Q6. 同業の人と話せるなら、どんなテーマがいいですか？（任意）',
    type: 'paragraph',
    required: false,
  },
  {
    title: 'Q7. 医療職向けの交流会があったら、参加してみたいですか？',
    type: 'single',
    choices: ['ぜひ参加したい', '内容によっては参加したい', '今は興味がない'],
  },
  {
    title: 'Q8. 参加しやすい形式は？（複数選択可）',
    type: 'multiple',
    choices: ['平日夜・オンライン', '平日夜・対面', '土日昼・対面', '土日昼・オンライン'],
  },
  {
    title: 'Q9. 集計結果レポートや交流会の案内を受け取りますか？',
    type: 'single',
    choices: ['受け取る', '受け取らない'],
    // skipContactIfDeclined が true のとき、この選択肢を選ぶと送信画面へ飛ぶ
    declineChoice: '受け取らない',
    // この設問の後に改ページを入れて Q10 を別ページにする
    breakAfter: { title: 'Q10. 連絡先（任意）', helpText: PRIVACY_NOTE },
  },
  {
    title: 'Q10. お名前（ニックネーム可）',
    type: 'text',
    required: false,
  },
  {
    title: 'Q10. メールアドレス、またはInstagram / LINEのID',
    helpText: '例: sample@example.com / Instagram: @xxxx / LINE: xxxx',
    type: 'text',
    required: false,
  },
];

// ===== 本体 =====
function createForm() {
  const form = FormApp.create(FORM_SETTINGS.title);
  form.setDescription(FORM_SETTINGS.description);
  form.setProgressBar(true);
  form.setConfirmationMessage('ご回答ありがとうございました。\n' + PRIVACY_NOTE);

  // 分岐先（改ページ）は設問を全部追加した後で決まるため、あとから選択肢を設定する
  const pendingBranches = [];

  QUESTIONS.forEach((q) => {
    const item = addQuestion_(form, q);

    if (q.breakAfter) {
      const page = form.addPageBreakItem().setTitle(q.breakAfter.title);
      if (q.breakAfter.helpText) page.setHelpText(q.breakAfter.helpText);
      if (FORM_SETTINGS.skipContactIfDeclined && q.declineChoice && q.type === 'single') {
        pendingBranches.push({ item: item, q: q });
      }
    }
  });

  // 末尾の注記
  form.addSectionHeaderItem().setTitle('個人情報の取り扱いについて').setHelpText(PRIVACY_NOTE);

  // Q9「受け取らない」→ 送信、「受け取る」→ 次のページ（Q10）へ
  pendingBranches.forEach(({ item, q }) => {
    item.setChoices(
      q.choices.map((c) =>
        item.createChoice(
          c,
          c === q.declineChoice
            ? FormApp.PageNavigationType.SUBMIT
            : FormApp.PageNavigationType.CONTINUE
        )
      )
    );
  });

  if (FORM_SETTINGS.createSpreadsheet) {
    const ss = SpreadsheetApp.create(FORM_SETTINGS.title + '（回答）');
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    Logger.log('集計スプレッドシート: ' + ss.getUrl());
  }

  Logger.log('フォーム編集URL: ' + form.getEditUrl());
  Logger.log('回答用URL: ' + form.getPublishedUrl());
}

function addQuestion_(form, q) {
  const required = q.required !== false;
  let item;

  switch (q.type) {
    case 'single':
      item = form.addMultipleChoiceItem().setChoiceValues(q.choices);
      if (q.other) item.showOtherOption(true);
      break;

    case 'multiple':
      item = form.addCheckboxItem().setChoiceValues(q.choices);
      if (q.other) item.showOtherOption(true);
      if (q.max) {
        item.setValidation(
          FormApp.createCheckboxValidation()
            .setHelpText(q.max + 'つまで選択してください')
            .requireSelectAtMost(q.max)
            .build()
        );
      }
      break;

    case 'text':
      item = form.addTextItem();
      break;

    case 'paragraph':
      item = form.addParagraphTextItem();
      break;

    default:
      throw new Error('未対応の type です: ' + q.type + '（' + q.title + '）');
  }

  item.setTitle(q.title).setRequired(required);
  if (q.helpText) item.setHelpText(q.helpText);
  return item;
}
