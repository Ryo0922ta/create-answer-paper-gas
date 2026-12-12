/** 文書全体の解析。候補は出力へ配置する前にパネルで確認する。 */
const DOCUMENT_ANALYSIS = {
  circle: Array.from('①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳㉑㉒㉓㉔㉕㉖㉗㉘㉙㉚㉛㉜㉝㉞㉟'),
  kana: Array.from('アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン'),
};

/** 編集パネルから問題文を受け取り、ログを記録しながら解析する。 */
function analyzeDocumentText(text, fallbackNumber) {
  return withOperationLog_('analyze_document', function () {
    return analyzeDocumentTextLogged_(text, fallbackNumber);
  }, function (result) { return { questionCount: result.length }; });
}

/** 問題文を大問ごとに分け、各大問の解析結果を返す。 */
function analyzeDocumentTextLogged_(text, fallbackNumber) {
  const source = String(text || '').replace(/\r\n?/g, '\n');
  if (!source.trim()) throw new Error('問題文を入力してください。');
  const headers = [];
  const heading = /^[ \t　]*(?:【[ \t　]*大問[ \t　]*([0-9０-９]{1,2})[ \t　]*】|大問[ \t　]*([0-9０-９]{1,2}))(.*)$/gm;
  let m;
  while ((m = heading.exec(source))) {
    const number = String(m[1] || m[2]).normalize('NFKC');
    const n = Number(number);
    if (n < 1 || n > 12) throw new Error('大問番号は1～12にしてください: ' + number);
    headers.push({at:m.index,bodyAt:heading.lastIndex,number,heading:String(m[3] || '').trim()});
  }
  let blocks;
  if (headers.length) {
    const used = new Set();
    blocks = headers.map((h,i) => {
      if (used.has(h.number)) throw new Error('大問' + h.number + 'が重複しています。');
      used.add(h.number);
      return {number:h.number, heading:h.heading, detectedBy:'行頭の大問見出し',
        body:source.slice(h.bodyAt, headers[i+1] ? headers[i+1].at : source.length)};
    });
  } else {
    const sections = parseQuestionText(source);
    const number = sections[0] && sections[0].questionNumber;
    const selected = number || String(fallbackNumber == null ? '' : fallbackNumber).trim().normalize('NFKC');
    if (!/^(?:[1-9]|1[0-2])$/.test(selected)) {
      throw new Error('大問の見出しがありません。「見出しがない場合の大問番号」に1～12を入力してください。');
    }
    blocks = [{number:selected,heading:'',body:source,
      detectedBy:number?'行頭の枝番（'+number+'-1. など）':'入力された大問番号'}];
  }
  return blocks.map(block => analyzeMajorBlock_(block));
}

/** 設定を変更せず、出力と同じ列分割で解析候補の枠を返す。 */
function previewAnalyzedDocument(questions) {
  if (!Array.isArray(questions)) throw new Error('解析候補を確認してください。');
  return questions.map(function (question, index) {
    const width = Number(question.width);
    const order = Number(question.order == null ? index + 1 : question.order);
    const result = { number: String(question.number || ''),
      order: Number.isFinite(order) ? order : 0,
      width: Number.isFinite(width) ? width : 0,
      index: index, groups: [] };
    if (!Number.isInteger(width) || width < 6 || width > 33 ||
        !Number.isInteger(order) || order < 1) {
      result.error = '大問の順番または幅を確認してください。';
      return result;
    }
    const details = [];
    result.groups = (Array.isArray(question.groups) ? question.groups : []).map(function (group) {
      const row = { path: String(group.path || ''), pattern: String(group.pattern || ''),
        frameCount: Number(group.frameCount), height: Number(group.height) };
      try {
        if (!Number.isInteger(row.frameCount) || row.frameCount < 1 || row.frameCount > 30 ||
            !Number.isInteger(row.height) || row.height < 1 || row.height > 10) {
          throw new Error('小問の枠数または高さを確認してください。');
        }
        const labels = Array.isArray(group.labels) ? group.labels.map(String) : [];
        if (row.pattern === '小問複合枠' && row.frameCount !== labels.length) {
          throw new Error('ラベル数と枠数を一致させてください。');
        }
        const detail = { rowLabel: String(group.rowLabel || ''), path: row.path, height: row.height,
          pattern: row.pattern, frameCount: row.frameCount, labels: labels,
          itemsPerFrame: Number(group.itemsPerFrame), shortAnswer: group.shortAnswer === true,
          weights: Array.isArray(group.weights) ? group.weights.map(Number) : [] };
        row.boxes = answerRowLayout_(width, detail);
        details.push(detail);
      } catch (error) {
        row.error = String(error.message || error);
      }
      return row;
    });
    result.totalFrames = result.groups.every(function (group) { return !group.error; })
      ? result.groups.reduce(function (sum, group) { return sum + group.frameCount; }, 0) : null;
    if (result.totalFrames !== null) {
      result.layouts = {
        vertical: questionAnswerLayout_(width, details, 'vertical'),
        packed: questionAnswerLayout_(width, details, 'packed'),
      };
    }
    return result;
  }).sort(function (a, b) { return a.order - b.order || a.index - b.index; });
}

/** 大問の題名・観点・配点を抽出し、小問ごとに解答欄を解析する。 */
function analyzeMajorBlock_(block) {
  const body = block.body;
  const rubricMatch = /[［\[【]\s*(知[・･\s]*技|思[・･\s]*判[・･\s]*表)\s*[］\]】]/.exec(block.heading + '\n' + body);
  const pointsMatch = /(?:合計|計|配点)\s*([0-9０-９]+)\s*点/.exec(block.heading + '\n' + body);
  const titleMatch = /(?:テーマ|題名)\s*[:：]\s*([^\n]+)/.exec(block.heading + '\n' + body);
  const title = (titleMatch ? titleMatch[1] : block.heading)
    .replace(/[［\[【].+?[］\]】]/g,'')
    .replace(/(?:合計|計|配点)\s*[0-9０-９]+\s*点/g,'').trim();
  const starts = [];
  const section = /^[ \t　]*([0-9０-９]+)[-－–]([0-9０-９]+)[.．、][ \t　]*/gm;
  let m;
  while ((m = section.exec(body))) {
    if (m[1].normalize('NFKC') === block.number) {
      starts.push({at:m.index,bodyAt:section.lastIndex,label:m[2].normalize('NFKC')});
    }
  }
  if (!starts.length) {
    const item = /^[ \t　]*(?:[（(]([0-9０-９]+)[）)]|問[ \t　]*([0-9０-９]+))[ \t　]*/gm;
    while ((m = item.exec(body))) {
      starts.push({at:m.index,bodyAt:item.lastIndex,label:(m[1] || m[2]).normalize('NFKC'),
        prefix:m[1] ? 'paren' : 'ask'});
    }
  }
  if (!starts.length) {
    const item = /^[ \t　]*[（(]([a-zA-ZＡ-Ｚａ-ｚぁ-んァ-ヶｦ-ﾟ]+)[）)][ \t　]*/gm;
    while ((m = item.exec(body))) {
      if (isKanaMarker_(m[1])) continue;
      starts.push({at:m.index,bodyAt:item.lastIndex,label:m[1].normalize('NFKC'),prefix:'paren'});
    }
  }
  const groups = [];
  if (starts.length) {
    starts.forEach((start,i) => {
      const text = body.slice(start.bodyAt, starts[i+1] ? starts[i+1].at : body.length);
      const path = block.number + '-' + (start.prefix === 'paren' ? '(' + start.label + ')' :
        start.prefix === 'ask' ? '問' + start.label : start.label);
      groups.push(...analyzeSubgroup_(block.number,start.label,path,text,start.prefix === 'paren'));
    });
  } else {
    groups.push(...analyzeSubgroup_(block.number,'1',block.number+'-1',body,false));
    groups.forEach(g => { g.status='要確認'; g.evidence+='／小問見出しがないためグループを仮作成'; });
  }
  return {
    number:block.number, detectedBy:block.detectedBy, title:title, rubric:rubricMatch ? rubricMatch[1] : '',
    points:pointsMatch ? pointsMatch[1] : '', groups,
    totalFrames:groups.reduce((n,g)=>n+g.frameCount,0),
    expectedFrames:'', order:Number(block.number), width:33, gap:1
  };
}

/** 小問を必要に応じて丸数字で分け、それぞれの解答欄を解析する。 */
function analyzeSubgroup_(number, label, path, text, hasParentMarker) {
  // ①の下に(A)(B)、②の下に(ｱ)～(ｷ)がある場合は、①と②を別の末端グループにする。
  const sub = [];
  const circleLine = /^[ \t　]*([①-⑳㉑-㉟])(?=[ \t　（(、．.])/gm;
  let m;
  while ((m = circleLine.exec(text))) sub.push({at:m.index,bodyAt:circleLine.lastIndex,label:m[1]});
  if (sub.length > 1) {
    const chunks = sub.map((s,i) => text.slice(s.bodyAt,sub[i+1] ? sub[i+1].at : text.length));
    if (chunks.some(chunk => /[（(][A-Za-zＡ-Ｚａ-ｚｦ-ﾟァ-ヶ][）)]|[ｦ-ﾟァ-ヶ]\s*[〜～~－-]\s*[ｦ-ﾟァ-ヶ]/.test(chunk))) {
      return sub.map((s,i) => analyzeLeaf_(number,label,path+s.label,chunks[i],s.label,false));
    }
  }
  return [analyzeLeaf_(number,label,path,text,'',hasParentMarker)];
}

/** 小問の本文から解答ラベルと枠数を推定し、判定根拠と確認の要否を返す。 */
function analyzeLeaf_(number, rowLabel, path, text, ownCircle, hasParentMarker) {
  // 選択肢欄の記号は解答欄の候補に含めない。
  const sections = text.split(/(?:^|\n)[ \t　]*(?:【選択肢】|\[選択肢\])/);
  const answerText = sections[0];
  const actualLines = answerText.split('\n').map(line => {
    const m = /^[ \t　]*([①-⑳㉑-㉟]|[（(][0-9０-９a-zA-ZＡ-Ｚａ-ｚｦ-ﾟァ-ヶ]+[）)]|\[[0-9A-Za-z]+\])/.exec(line);
    return m ? m[1] : '';
  }).filter(Boolean).filter(x=>x!==ownCircle);
  const spans = expandAnswerRanges_(answerText);
  let labels, evidence, status='自動';
  const candidates=actualLines.filter(x=>!hasParentMarker ||
    x!== '('+rowLabel+')' && x!== '（'+rowLabel+'）');
  if (candidates.length>=2 && !ownCircle) {
    labels=uniqueSymbols_(candidates);
    evidence='行頭の解答記号';
  } else if (spans.length) {
    const primary = spans.find(x=>DOCUMENT_ANALYSIS.circle.includes(x[0])) || spans[0];
    labels=primary;
    evidence='連続記号を展開';
    if (spans.length>1 && /組み合わせ|組合せ/.test(answerText)) {
      evidence+='／組み合わせ：1枠に2項目';
    } else if (spans.length>1) status='要確認';
  } else {
    labels=uniqueSymbols_(collectAnswerLabels_(answerText,hasParentMarker?'('+rowLabel+')':'',false)
      .filter(x=>x!==ownCircle));
    evidence=labels.length ? '本文の記号' : '記号なし：記述欄';
  }
  const compound = spans.length>1 && /組み合わせ|組合せ/.test(answerText) &&
    labels.length === spans.find(x=>DOCUMENT_ANALYSIS.circle.includes(x[0]))?.length;
  if (/【選択肢】|\[選択肢\]/.test(text) && !labels.length) status='要確認';
  let frameCount=labels.length || 1;
  const countPhrase=/(?:([2-9２-９])\s*つ|二つ|２つ)の[^。\n]{0,32}?(?:答え|挙げ|書き)/.exec(answerText) ||
    /(?:([2-9２-９])\s*つ|二つ|２つ)の[^。\n]{0,18}/.exec(answerText);
  if (!labels.length && countPhrase) {
    frameCount=countPhrase[1] ? Number(countPhrase[1].normalize('NFKC')) : 2;
    evidence='「'+countPhrase[0]+'」から'+frameCount+'枠を推定';status='要確認';
  }
  const xy=/\bX\s*と\s*Y\b/.test(answerText);
  if (!labels.length && xy) {labels=['X','Y'];frameCount=2;evidence='XとYの2つの空欄';}
  if (labels.length>15) status='要確認'; // 33列では狭くなることが多い
  return {path,rowLabel,labels,weights:labels.map(()=>1),frameCount,expectedFrames:'',itemsPerFrame:compound?2:1,
    pattern:labels.length?'小問複合枠':'記述欄',height:2,
    shortAnswer:sections.length>1 && frameCount===1 && !labels.length,
    evidence,status,sourceText:text.trim().slice(0,180)};
}

/** 記号を最初に現れた順に並べたまま重複を除く。 */
function uniqueSymbols_(symbols) {
  const seen=new Set();
  return symbols.filter(x=>{if(seen.has(x))return false;seen.add(x);return true;});
}

/** ①〜④などの範囲表記を個々の解答ラベルに展開する。 */
function expandAnswerRanges_(text) {
  const ranges=[];
  const re=/([①-⑳㉑-㉟]|[（(][a-zA-Zａ-ｚＡ-Ｚｦ-ﾟァ-ヶ][）)]|[ｦ-ﾟァ-ヶ])\s*[〜～~－-]\s*([①-⑳㉑-㉟]|[（(][a-zA-Zａ-ｚＡ-Ｚｦ-ﾟァ-ヶ][）)]|[ｦ-ﾟァ-ヶ])/g;
  let m;
  // 「（ア〜ケ）」「（A〜I）」は範囲全体を括弧で囲む表記。
  const enclosing=/[（(]([a-zA-Zｦ-ﾟァ-ヶ])\s*[〜～~－-]\s*([a-zA-Zｦ-ﾟァ-ヶ])[）)]/g;
  let enclosed;
  while ((enclosed=enclosing.exec(text))) {
    const a=rangeSequence_('('+enclosed[1]+')'), b=rangeSequence_('('+enclosed[2]+')');
    if (!a || !b || a.kind!==b.kind) continue;
    const first=a.sequence.indexOf(a.value),last=a.sequence.indexOf(b.value);
    if(first>=0 && last>=first && last-first<=35) ranges.push(a.sequence.slice(first,last+1).map(v=>'('+v+')'));
  }
  while ((m=re.exec(text))) {
    const a=rangeSequence_(m[1]), b=rangeSequence_(m[2]);
    if (!a || !b || a.kind!==b.kind || a.wrapped!==b.wrapped) continue;
    const first=a.sequence.indexOf(a.value), last=a.sequence.indexOf(b.value);
    if (first<0 || last<first || last-first>35) continue;
    ranges.push(a.sequence.slice(first,last+1).map(v=>a.wrapped?'('+v+')':v));
  }
  return ranges;
}

/** 範囲の端の記号を判別し、展開に使う文字列の並びを返す。 */
function rangeSequence_(token) {
  if (DOCUMENT_ANALYSIS.circle.includes(token)) return {kind:'circle',value:token,
    sequence:DOCUMENT_ANALYSIS.circle,wrapped:false};
  const wrapped=/^[（(].+[）)]$/.test(token);
  const inner=(wrapped?token.slice(1,-1):token).normalize('NFKC');
  if (/^[ア-ン]$/.test(inner)) return {kind:'kana',value:inner,
    sequence:DOCUMENT_ANALYSIS.kana,wrapped};
  if (wrapped && /^[A-Z]$/.test(inner)) return {kind:'upper',value:inner,
    sequence:Array.from('ABCDEFGHIJKLMNOPQRSTUVWXYZ'),wrapped};
  if (wrapped && /^[a-z]$/.test(inner)) return {kind:'lower',value:inner,
    sequence:Array.from('abcdefghijklmnopqrstuvwxyz'),wrapped};
  return null;
}

/** 大問見出しがない文書から、行頭の枝番と解答ラベルを取り出す。 */
function parseQuestionText(text) {
  const source = String(text || '').replace(/\r\n?/g, '\n');
  // 「4-1.」のような節番号がある場合、これを小問グループの境界にする。
  // 本文中の (1)、(a)、① はそのグループの解答欄ラベルとして扱う。
  const sectionMarker = /^[ \t　]*([0-9０-９]+)[-－–]([0-9０-９]+)[.．、][ \t　]*/gm;
  const sections = [];
  let match;
  while ((match = sectionMarker.exec(source)) !== null) {
    sections.push({at: match.index, bodyAt: sectionMarker.lastIndex,
      questionNumber: match[1].normalize('NFKC'),
      rowLabel: match[2].normalize('NFKC')});
  }
  if (sections.length) {
    const parents = new Set(sections.map(section => section.questionNumber));
    if (parents.size > 1) {
      throw new Error('異なる大問番号が混在しています。大問1件分ずつ貼り付けてください。');
    }
    return sections.map((section, index) => {
      const body = source.slice(section.bodyAt,
        sections[index + 1] ? sections[index + 1].at : source.length);
      const labels = collectAnswerLabels_(body, '', true);
      return {
        questionNumber: section.questionNumber,
        rowLabel: section.rowLabel,
        labels: labels,
        weights: labels.map(() => 1),
        height: 2,
        sourceText: body.trim(),
        suggestedPattern: labels.length ? 'sub_parens' : 'essay'
      };
    });
  }
  // 従来の行頭括弧形式も引き続き解析する。
  const marker = /^[ \t　]*[（(]([0-9０-９a-zA-ZＡ-Ｚａ-ｚぁ-んァ-ヶｦ-ﾟ]+)[）)]/gm;
  const points = [];
  while ((match = marker.exec(source)) !== null) {
    if (isKanaMarker_(match[1])) continue;
    points.push({at: match.index + match[0].search(/[（(]/), label: match[1]});
  }
  return points.map((point, index) => {
    const chunk = source.slice(point.at, points[index + 1] ? points[index + 1].at : source.length);
    const own = '(' + point.label.normalize('NFKC') + ')';
    const labels = collectAnswerLabels_(chunk, own, false);
    return {
      rowLabel: point.label.normalize('NFKC'), labels: labels,
      weights: labels.map(() => 1), height: 2,
      sourceText: chunk.trim(),
      suggestedPattern: labels.length ? 'sub_parens' : 'essay'
    };
  });
}

/** 小問番号などを除き、本文から重複のない解答ラベル候補を集める。 */
function collectAnswerLabels_(chunk, own, preferLineStarts) {
  const symbols = /([（(][ \t　]*[0-9０-９a-zA-ZＡ-Ｚａ-ｚぁ-んァ-ヶｦ-ﾟ]+[ \t　]*[）)]|\[[0-9０-９a-zA-ZＡ-Ｚａ-ｚ]+\]|〔[0-9０-９a-zA-ZＡ-Ｚａ-ｚ]+〕|【[0-9０-９a-zA-ZＡ-Ｚａ-ｚ]+】|[①-⑳㉑-㉟])/g;
  const candidateLines = chunk.split('\n').map(line => {
    const m = /^[ \t　]*([（(][ \t　]*[0-9０-９a-zA-ZＡ-Ｚａ-ｚぁ-んァ-ヶｦ-ﾟ]+[ \t　]*[）)]|\[[0-9０-９a-zA-ZＡ-Ｚａ-ｚ]+\]|〔[0-9０-９a-zA-ZＡ-Ｚａ-ｚ]+〕|【[0-9０-９a-zA-ZＡ-Ｚａ-ｚ]+】|[①-⑳㉑-㉟])/.exec(line);
    return m ? m[1] : null;
  }).filter(Boolean);
  const candidates = preferLineStarts && candidateLines.length ? candidateLines : (chunk.match(symbols) || []);
  const seen = new Set(), labels = [];
  candidates.forEach(symbol => {
    const normalized = normalizeMarker_(symbol);
    if (normalized === own || isKanaSymbol_(symbol) || seen.has(normalized)) return;
    seen.add(normalized);
    labels.push(normalized);
  });
  return labels;
}

/** 丸括弧付きの記号を半角括弧にそろえ、中身の空白と表記ゆれを整える。 */
function normalizeMarker_(value) {
  const m = value.match(/^[（(]([^）)]+)[）)]$/);
  return m ? '(' + m[1].trim().normalize('NFKC') + ')' : value;
}

/** 記号を正規化して、カタカナや長音符だけかを判定する。 */
function isKanaMarker_(value) {
  return /^[ァ-ヶー]+$/.test(value.normalize('NFKC'));
}

/** 丸括弧の中が余分な空白のないカタカナ記号かを判定する。 */
function isKanaSymbol_(value) {
  const m = value.match(/^[（(]([^）)]+)[）)]$/);
  return !!m && m[1] === m[1].trim() && isKanaMarker_(m[1]);
}
