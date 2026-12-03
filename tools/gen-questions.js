// Generates apps-script/Questions.gs; all numbers computed by code.
const fs = require('fs');
const Q = [];
let n = 0;
function add(level, text, correct, wrong, explain) {
  const all = [correct, ...wrong].map(String);
  if (new Set(all).size !== 4) throw new Error('dup options: ' + text + ' ' + all);
  const pos = (n * 3 + 1) % 4; n++;
  const opts = wrong.map(String); opts.splice(pos, 0, String(correct));
  Q.push([n, level, text, opts[0], opts[1], opts[2], opts[3], 'ABCD'[pos], explain]);
}
const D = 'Dễ', T = 'Trung bình', K = 'Khó';
// ---- Dễ
let a = 6, b = 7; add(D, `${a} × ${b} = ?`, a*b, [a*b+a, a*b-b, a+b], `${a} × ${b} = ${a*b} (bảng nhân ${a}).`);
a = 56; b = 8; add(D, `${a} : ${b} = ?`, a/b, [a/b+1, a/b-1, a-b], `Vì ${b} × ${a/b} = ${a} nên ${a} : ${b} = ${a/b}.`);
a = 9; b = 5; add(D, `${a} × ${b} = ?`, a*b, [a*b+b, a*b-a, a+b], `${a} × ${b} = ${a*b} (bảng nhân ${b}).`);
a = 72; b = 9; add(D, `${a} : ${b} = ?`, a/b, [a/b+2, a/b-1, a-b], `Vì ${b} × ${a/b} = ${a} nên ${a} : ${b} = ${a/b}.`);
add(D, 'Số 507 đọc là gì?', 'Năm trăm linh bảy', ['Năm trăm bảy mươi', 'Năm mươi bảy', 'Năm trăm mười bảy'], 'Số 507 có 5 trăm, 0 chục, 7 đơn vị nên đọc là "năm trăm linh bảy".');
a = 468; b = 486; add(D, `Điền dấu thích hợp: ${a} ... ${b}`, '<', ['>', '=', 'Không so sánh được'], `Hai số cùng 4 trăm; hàng chục: 6 < 8 nên ${a} < ${b}.`);
a = 345; b = 423; add(D, `${a} + ${b} = ?`, a+b, [a+b+100, a+b-10, a+b+10], `${a} + ${b} = ${a+b} (cộng từng hàng, không nhớ).`);
a = 879; b = 356; add(D, `${a} − ${b} = ?`, a-b, [a-b+100, a-b-10, a-b+10], `${a} − ${b} = ${a-b} (trừ từng hàng, không nhớ).`);
add(D, 'Số lớn nhất trong các số 705, 750, 507, 570 là số nào?', 750, [705, 507, 570], 'So sánh hàng trăm: 7 trăm lớn nhất; 750 có hàng chục 5 lớn hơn 705 nên 750 lớn nhất.');
a = 4; b = 7; add(D, `Mỗi hộp có ${a} cái bánh. ${b} hộp như vậy có bao nhiêu cái bánh?`, a*b, [a+b, a*b+a, a*b-b], `Số bánh là ${a} × ${b} = ${a*b} (cái bánh).`);
// ---- Trung bình
a = 124; b = 3; add(T, `${a} × ${b} = ?`, a*b, [a*b+30, a*b-100, a*b+300], `${a} × ${b} = ${a*b}.`);
a = 846; b = 2; add(T, `${a} : ${b} = ?`, a/b, [a/b+10, a/b-100, a/b+100], `${a} : ${b} = ${a/b}.`);
a = 47; b = 5; add(T, `${a} × ${b} = ?`, a*b, [a*b+10, a*b-20, a*b+50], `${a} × ${b} = ${a*b} (nhân có nhớ).`);
a = 8; b = 6; add(T, `Gấp ${a} lên ${b} lần được bao nhiêu?`, a*b, [a+b, a*b+a, a*b-b], `Gấp ${a} lên ${b} lần: ${a} × ${b} = ${a*b}.`);
a = 72; b = 8; add(T, `Giảm ${a} đi ${b} lần được bao nhiêu?`, a/b, [a-b, a/b+2, a/b-3], `Giảm ${a} đi ${b} lần: ${a} : ${b} = ${a/b}.`);
add(T, 'Đồng hồ chỉ 3 giờ 45 phút. Còn cách nói nào đúng?', '4 giờ kém 15 phút', ['3 giờ kém 15 phút', '4 giờ kém 45 phút', '3 giờ 15 phút'], '60 − 45 = 15 nên 3 giờ 45 phút còn gọi là 4 giờ kém 15 phút.');
a = 3; b = 5; add(T, `${a} cm ${b} mm = ... mm`, a*10+b, [a+b, a*100+b, a*10+b*10], `1 cm = 10 mm nên ${a} cm = ${a*10} mm; ${a*10} + ${b} = ${a*10+b} mm.`);
a = 2; b = 300; add(T, `${a} kg ${b} g = ... g`, a*1000+b, [a*100+b, a*1000+b*10, a+b], `1 kg = 1000 g nên ${a} kg = ${a*1000} g; ${a*1000} + ${b} = ${a*1000+b} g.`);
a = 500; b = 3; add(T, `Mỗi chai có ${a} ml nước. ${b} chai như vậy có bao nhiêu ml?`, a*b, [a+b, a*b/10, a*b+500], `${a} × ${b} = ${a*b} (ml).`);
a = 35; b = 5; add(T, `Một phần ${['','','hai','ba','bốn','năm'][b]} của ${a} là bao nhiêu?`, a/b, [a-b, a/b+2, a*b], `Một phần ${b} của ${a} là ${a} : ${b} = ${a/b}.`);
// ---- Khó
{ const bx = 5, per = 24, sold = 38, tot = bx*per, left = tot-sold;
  add(K, `Cửa hàng có ${bx} thùng trứng, mỗi thùng ${per} quả. Đã bán ${sold} quả. Hỏi còn lại bao nhiêu quả trứng?`, left, [tot, left+10, bx*per+sold], `Có tất cả ${bx} × ${per} = ${tot} quả; còn lại ${tot} − ${sold} = ${left} quả.`); }
{ const an = 45, k = 3, binh = an*k, both = an+binh;
  add(K, `An có ${an} viên bi. Bình có số bi gấp ${k} lần số bi của An. Hỏi cả hai bạn có bao nhiêu viên bi?`, both, [binh, both+an, an*k*k], `Bình có ${an} × ${k} = ${binh} viên; cả hai có ${an} + ${binh} = ${both} viên.`); }
{ const l = 15, w = 8, p = (l+w)*2;
  add(K, `Hình chữ nhật có chiều dài ${l} cm, chiều rộng ${w} cm. Chu vi hình chữ nhật là bao nhiêu?`, p+' cm', [(l*w)+' cm', (l+w)+' cm', (p+10)+' cm'], `Chu vi = (${l} + ${w}) × 2 = ${p} cm.`); }
{ const l = 12, w = 7, s = l*w;
  add(K, `Hình chữ nhật có chiều dài ${l} cm, chiều rộng ${w} cm. Diện tích hình chữ nhật là bao nhiêu?`, s+' cm²', [((l+w)*2)+' cm²', (s+10)+' cm²', (l+w)+' cm²'], `Diện tích = ${l} × ${w} = ${s} cm².`); }
{ const c = 9, p = c*4;
  add(K, `Hình vuông có cạnh ${c} cm. Chu vi hình vuông là bao nhiêu?`, p+' cm', [(c*c)+' cm', (c*2)+' cm', (p+4)+' cm'], `Chu vi hình vuông = cạnh × 4 = ${c} × 4 = ${p} cm.`); }
{ const c = 8, s = c*c;
  add(K, `Hình vuông có cạnh ${c} cm. Diện tích hình vuông là bao nhiêu?`, s+' cm²', [(c*4)+' cm²', (s+8)+' cm²', (c*2)+' cm²'], `Diện tích hình vuông = cạnh × cạnh = ${c} × ${c} = ${s} cm².`); }
{ const x = 45, y = 18, z = 3, v = (x-y)*z;
  add(K, `Giá trị của biểu thức (${x} − ${y}) × ${z} là bao nhiêu?`, v, [x-y*z, v+z, x-y+z], `Tính trong ngoặc trước: ${x} − ${y} = ${x-y}; rồi ${x-y} × ${z} = ${v}.`); }
{ const x = 3, y = 14, z = 6, w = 25, v = x*(y+z)-w;
  add(K, `Giá trị của biểu thức ${x} × (${y} + ${z}) − ${w} là bao nhiêu?`, v, [x*y+z-w, v+w, x*(y+z)+w], `Trong ngoặc: ${y} + ${z} = ${y+z}; nhân: ${x} × ${y+z} = ${x*(y+z)}; trừ: ${x*(y+z)} − ${w} = ${v}.`); }
{ const x = 4999; add(K, `Số liền sau của ${x} là số nào?`, x+1, [x-1, x+10, x+100], `Số liền sau hơn số đó 1 đơn vị: ${x} + 1 = ${x+1}.`); }
{ const v = 7*1000+0*100+4*10+5;
  add(K, 'Số gồm 7 nghìn, 0 trăm, 4 chục và 5 đơn vị viết là số nào?', v, [7405, 745, 7450], `7 nghìn → 7000; 0 trăm; 4 chục → 40; 5 đơn vị → 5. Số đó là ${v}.`); }
if (Q.length !== 30) throw new Error('count ' + Q.length);
const hdr = ['ID','Level','Question','A','B','C','D','Correct','Explain'];
fs.writeFileSync(process.argv[2],
  '// Generated by tools/gen-questions.js. Edit the Questions tab in the Sheet, not this file.\nvar QUESTION_HEADER = ' + JSON.stringify(hdr) + ';\nvar QUESTION_SEED = ' + JSON.stringify(Q, null, 0).replace(/\],\[/g, '],\n[') + ';\n', 'utf8');
console.log('ok', Q.length, Q.map(q => q[7]).join(''));
