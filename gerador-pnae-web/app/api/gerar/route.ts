import {NextRequest,NextResponse} from 'next/server';
import * as XLSX from 'xlsx';
import {Document,Packer,Paragraph,TextRun,Table,TableRow,TableCell,WidthType,TableLayoutType,AlignmentType,HeadingLevel,PageBreak,Header,ImageRun} from 'docx';
import {readFile} from 'node:fs/promises';
import {existsSync} from 'node:fs';
import path from 'node:path';
export const runtime='nodejs';
const money=(n:number)=>new Intl.NumberFormat('pt-BR',{style:'currency',currency:'BRL'}).format(Number(n)||0);
const num=(n:number)=>new Intl.NumberFormat('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2}).format(Number(n)||0);
const str=(v:any)=>v===undefined||v===null?'':String(v).trim();
const formatDate=(v:any)=>{
 if(v===undefined||v===null||v==='')return '';
 if(v instanceof Date&&!Number.isNaN(v.getTime()))return new Intl.DateTimeFormat('pt-BR',{timeZone:'UTC'}).format(v);
 const s=String(v).trim();
 const d=new Date(s);
 if(!Number.isNaN(d.getTime())&&/[T]|GMT|UTC|Z$/.test(s))return new Intl.DateTimeFormat('pt-BR',{timeZone:'UTC'}).format(d);
 if(/^\\d{4}-\\d{2}-\\d{2}$/.test(s)){const [y,m,day]=s.split('-');return day+'/'+m+'/'+y;}
 return s;
};
const norm=(v:any)=>str(v).normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/\s+/g,' ').toUpperCase();
const val=(wb:XLSX.WorkBook,sn:string,cell:string)=>wb.Sheets[sn]?.[cell]?.v;
function declarationText(wb:XLSX.WorkBook,cell:string,coop:any){
 const formula=String(wb.Sheets.DECLARACOES?.[cell]?.f||'');
 if(!formula) return str(wb.Sheets.DECLARACOES?.[cell]?.v);
 const parts=[...formula.matchAll(/"((?:[^"]|"")*)"/g)].map(m=>m[1].replace(/""/g,'"'));
 if(cell==='A4') return [parts[0]||'',coop.cnpj,parts[1]||'',coop.representante,parts[2]||'',coop.cpfRep,...parts.slice(3)].join('').replace(/\\s+/g,' ').trim();
 if(cell==='A14') return [parts[0]||'',coop.representante,parts[1]||'',coop.cpfRep,...parts.slice(2)].join('').replace(/\\s+/g,' ').trim();
 return parts.join('').trim();
}
function p(text:string,bold=false){return new Paragraph({spacing:{after:100},children:[new TextRun({text,bold})]});}
function table(headers:string[],rows:string[][]){
 const widths=headers.length===7?[500,2050,1050,1450,1450,1250,1550]:headers.length===6?[500,2400,900,1450,1550,1500]:headers.length===2?[2600,6700]:headers.map(()=>Math.floor(9300/headers.length));
 const cell=(text:string,i:number,header:boolean)=>new TableCell({width:{size:widths[i],type:WidthType.DXA},margins:{top:65,bottom:65,left:75,right:75},children:[new Paragraph({alignment:AlignmentType.CENTER,spacing:{before:0,after:0},children:[new TextRun({text:String(text),bold:header,size:header?17:16})]})]});
 return new Table({width:{size:9300,type:WidthType.DXA},columnWidths:widths,layout:TableLayoutType.FIXED,rows:[new TableRow({tableHeader:true,cantSplit:true,children:headers.map((x,i)=>cell(x,i,true))}),...rows.map(row=>new TableRow({cantSplit:true,children:row.map((x,i)=>cell(x,i,false))}))]});
}
export async function POST(req:NextRequest){try{
 const fd=await req.formData();const file=fd.get('arquivo');if(!(file instanceof File))return NextResponse.json({error:'Selecione uma planilha Excel.'},{status:400});
 if(!/\.(xlsx|xlsm)$/i.test(file.name))return NextResponse.json({error:'Formato inválido. Envie um arquivo .xlsx ou .xlsm.'},{status:400});
 const bytes=Buffer.from(await file.arrayBuffer());if(bytes.length>12*1024*1024)return NextResponse.json({error:'Arquivo acima de 12 MB.'},{status:400});
 const wb=XLSX.read(bytes,{type:'buffer',cellDates:true,cellNF:false,cellText:false});
 const required=['DADOS_COOPERATIVA','AGRICULTORES','PRODUTOS','LANCAMENTOS','DECLARACOES'];for(const s of required)if(!wb.Sheets[s])return NextResponse.json({error:`A planilha não contém a aba obrigatória "${s}". Use o modelo de projetos PNAE da cooperativa.`},{status:400});
 const coop={nome:str(val(wb,'DADOS_COOPERATIVA','B5')),cnpj:str(val(wb,'DADOS_COOPERATIVA','D5')),caf:str(val(wb,'DADOS_COOPERATIVA','B6')),email:str(val(wb,'DADOS_COOPERATIVA','D6')),telefone:str(val(wb,'DADOS_COOPERATIVA','B7')),endereco:str(val(wb,'DADOS_COOPERATIVA','D7')),associados:str(val(wb,'DADOS_COOPERATIVA','B8')),representante:str(val(wb,'DADOS_COOPERATIVA','B9')),cpfRep:str(val(wb,'DADOS_COOPERATIVA','D9')),emailRep:str(val(wb,'DADOS_COOPERATIVA','B10')),telRep:str(val(wb,'DADOS_COOPERATIVA','D10')),telAlt:str(val(wb,'DADOS_COOPERATIVA','B11')),endRep:str(val(wb,'DADOS_COOPERATIVA','D11')),banco:str(val(wb,'DADOS_COOPERATIVA','B12')),agencia:str(val(wb,'DADOS_COOPERATIVA','D12')),conta:str(val(wb,'DADOS_COOPERATIVA','B13')),pix:str(val(wb,'DADOS_COOPERATIVA','D13'))};
 const ao=XLSX.utils.sheet_to_json<any[]>(wb.Sheets.AGRICULTORES,{header:1,raw:true,defval:''});const farmers=new Map<string,any>();const warnings:string[]=[];
 const cafRows=XLSX.utils.sheet_to_json<any[]>(wb.Sheets.CAF,{header:1,raw:true,defval:''});const cafByName=new Map<string,{cpf:string,caf:string,local:string}>();
 for(let i=1;i<cafRows.length;i++){const cr=cafRows[i]||[];const nm=str(cr[1]);if(nm)cafByName.set(norm(nm),{cpf:str(cr[3]),caf:str(cr[4]),local:str(cr[2])});}
 for(let i=4;i<ao.length;i++){const r=ao[i]||[];const name=str(r[1]);if(!name)continue;const key=norm(name);if(farmers.has(key))warnings.push(`Nome de agricultor repetido na aba AGRICULTORES: ${name}.`);const cafData=cafByName.get(key);farmers.set(key,{nome:name,cpf:str(r[2])&&!String(r[2]).startsWith('=')?str(r[2]):(cafData?.cpf||''),caf:str(r[3])&&!String(r[3]).startsWith('=')?str(r[3]):(cafData?.caf||''),segmento:str(r[4]),genero:str(r[5]),local:str(r[6])||cafData?.local||'',credito:r[7]===''?null:Number(r[7]),observacoes:str(r[8])});}
 const po=XLSX.utils.sheet_to_json<any[]>(wb.Sheets.PRODUTOS,{header:1,raw:true,defval:''});const products=new Map<string,any>();for(let i=4;i<po.length;i++){const r=po[i]||[];const name=str(r[1]);if(name)products.set(norm(name),{nome:name,unidade:str(r[2]),preco:Number(r[3])||0});}
 const lo=XLSX.utils.sheet_to_json<any[]>(wb.Sheets.LANCAMENTOS,{header:1,raw:true,defval:''});const entries:any[]=[];
 for(let i=4;i<lo.length;i++){const r=lo[i]||[];const farmer=str(r[1]),product=str(r[2]);if(!farmer&&!product)continue;if(!farmer||!product){warnings.push(`Linha ${i+1} da aba LANCAMENTOS: agricultor ou produto não informado; lançamento ignorado.`);continue;}
 const f=farmers.get(norm(farmer));const base=products.get(norm(product));if(!f){warnings.push(`Linha ${i+1}: agricultor "${farmer}" não encontrado no cadastro AGRICULTORES; lançamento ignorado.`);continue;}if(!base)warnings.push(`Linha ${i+1}: produto "${product}" não encontrado no cadastro PRODUTOS.`);
 const qty=Number(r[4])||0,rawPrice=r[5],rawTotal=r[6],price=rawPrice===''||String(rawPrice).startsWith('=')||!Number.isFinite(Number(rawPrice))?(base?.preco||0):Number(rawPrice),entered=rawTotal===''||String(rawTotal).startsWith('=')||!Number.isFinite(Number(rawTotal))?null:Number(rawTotal),calc=qty*price,total=entered===null?calc:entered;
 if(qty<=0)warnings.push(`Linha ${i+1}: quantidade nula ou negativa para ${product}.`);if(price<=0)warnings.push(`Linha ${i+1}: preço unitário nulo ou negativo para ${product}.`);
 if(entered!==null&&Math.abs(entered-calc)>0.02)warnings.push(`Linha ${i+1}: total informado (${money(entered)}) difere de quantidade × preço (${money(calc)}).`);
 if(f&&(!f.cpf||!f.caf))warnings.push(`Cadastro incompleto de ${farmer}: CPF ou CAF ausente.`);
 entries.push({farmer,farmerKey:norm(farmer),product,unit:str(r[3])||base?.unidade||'',qty,price,total,sourceLine:i+1});
 }
 if(!entries.length)return NextResponse.json({error:'Não encontrei lançamentos preenchidos na aba LANCAMENTOS.'},{status:400});
 if(!coop.nome||!coop.cnpj||!coop.representante)warnings.push('Dados institucionais incompletos na aba DADOS_COOPERATIVA.');
 const byFarmer=new Map<string,any[]>(),byProduct=new Map<string,any[]>();for(const e of entries){if(!byFarmer.has(e.farmerKey))byFarmer.set(e.farmerKey,[]);byFarmer.get(e.farmerKey)!.push(e);if(!byProduct.has(norm(e.product)))byProduct.set(norm(e.product),[]);byProduct.get(norm(e.product))!.push(e);}
 const callData={numero:str(val(wb,'DADOS DA CHAMADA','B4')),data:formatDate(val(wb,'DADOS DA CHAMADA','B5')),entidade:str(val(wb,'DADOS DA CHAMADA','B6')),cnpjEntidade:str(val(wb,'DADOS DA CHAMADA','B7')),municipio:str(val(wb,'DADOS DA CHAMADA','B8')),uf:str(val(wb,'DADOS DA CHAMADA','B9'))||'MT',localEntrega:str(val(wb,'DADOS DA CHAMADA','B10')),dataProjeto:formatDate(val(wb,'DADOS DA CHAMADA','B11'))};
 const municipality=callData.municipio?(callData.uf?`${callData.municipio}/${callData.uf}`:callData.municipio):'';
 const total=entries.reduce((a,e)=>a+e.total,0);const docChildren:any[]=[];
 docChildren.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:100},children:[new TextRun({text:'PROJETO DE VENDA DE ALIMENTOS DA AGRICULTURA FAMILIAR PARA O PNAE',bold:true,size:27})]}));docChildren.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:250},children:[new TextRun({text:'GRUPO FORMAL – COOPERVALES',bold:true,size:24})]}));docChildren.push(p(`Chamada Pública nº: ${callData.numero||'__________________________'}     Data: ${callData.data||'____/____/________'}`));
 docChildren.push(new Paragraph({text:'1. DADOS DO GRUPO FORMAL',heading:HeadingLevel.HEADING_1}));docChildren.push(table(['Campo','Informação'],[['Nome do Grupo Formal',coop.nome],['CNPJ',coop.cnpj],['Nº do CAF Pessoa Jurídica (PJ)',coop.caf],['E-mail',coop.email],['Telefone',coop.telefone],['Endereço',coop.endereco],['Nº de associados/cooperados',coop.associados],['Nº de participantes com CAF PF no projeto',String(byFarmer.size)]]));
 docChildren.push(new Paragraph({text:'2. REPRESENTANTE LEGAL',heading:HeadingLevel.HEADING_1}));docChildren.push(table(['Campo','Informação'],[['Nome do representante legal',coop.representante],['CPF',coop.cpfRep],['E-mail',coop.emailRep],['Telefone',coop.telRep],['Telefone alternativo',coop.telAlt],['Endereço',coop.endRep]]));
 docChildren.push(new Paragraph({text:'3. DADOS BANCÁRIOS (COOPERATIVA, ASSOCIAÇÃO, EFR)',heading:HeadingLevel.HEADING_1}));docChildren.push(table(['Campo','Informação'],[['Banco',coop.banco],['Agência',coop.agencia],['Conta corrente',coop.conta],['PIX',coop.pix]]));
 docChildren.push(new Paragraph({text:'4. IDENTIFICAÇÃO DOS(AS) FORNECEDORES(AS) PARTICIPANTES DO GRUPO FORMAL',heading:HeadingLevel.HEADING_1}));docChildren.push(table(['Nº','Nome do(a) agricultor(a)','CPF','Número do CAF PF','Segmento prioritário','Gênero','Localidade','Observações'],[...byFarmer.keys()].map((key,i)=>{const f=farmers.get(key)||{};return[String(i+1),f.nome||byFarmer.get(key)![0].farmer,f.cpf||'',f.caf||'',f.segmento||'',f.genero||'',f.local||'',f.observacoes||''];})));
 docChildren.push(new Paragraph({text:'5. RELAÇÃO DOS PRODUTOS POR AGRICULTOR(A)',heading:HeadingLevel.HEADING_1}));
 let ix=0;for(const [key,items] of byFarmer){ix++;const f=farmers.get(key)||{};docChildren.push(p(`${ix}. Nome do(a) agricultor(a): ${f.nome||items[0].farmer}`,true));docChildren.push(p(`CPF: ${f.cpf||'Não informado'}     CAF: ${f.caf||'Não informado'}`));docChildren.push(p(`Valor total da proposta do(a) agricultor(a): ${money(items.reduce((a,e)=>a+e.total,0))}`,true));docChildren.push(table(['Nº','Alimento','Unidade','Quantidade','Preço unitário','Preço total'],items.map((e:any,i:number)=>[String(i+1),e.product,e.unit,num(e.qty),money(e.price),money(e.total)])));docChildren.push(p(' '));}
 docChildren.push(new Paragraph({text:'6. TOTALIZAÇÃO DOS ALIMENTOS E VALOR TOTAL DO PROJETO',heading:HeadingLevel.HEADING_1}));docChildren.push(table(['Nº','Alimento','Unidade','Quantidade total','Preço médio','Preço total'],[...byProduct.entries()].map(([key,items],i)=>{const q=items.reduce((a,e)=>a+e.qty,0),v=items.reduce((a,e)=>a+e.total,0);return[String(i+1),items[0].product,items[0].unit,num(q),money(q?v/q:0),money(v)]})));docChildren.push(p(`VALOR TOTAL DO PROJETO: ${money(total)}`,true));
 docChildren.push(new Paragraph({text:'7. VALOR TOTAL DA PROPOSTA POR AGRICULTOR(A)',heading:HeadingLevel.HEADING_1}));docChildren.push(table(['Agricultor(a)','Valor no projeto','Crédito informado','Saldo do crédito'],[...byFarmer.entries()].map(([key,items])=>{const f=farmers.get(key)||{},v=items.reduce((a,e)=>a+e.total,0),c=f.credito;return[f.nome||items[0].farmer,money(v),c===null||c===undefined||Number.isNaN(c)?'Não informado':money(c),c===null||c===undefined||Number.isNaN(c)?'Não calculado':money(c-v)];})));
 const resolveText=(value:string)=>{let t=value;const atendimento=municipality;if(callData.numero)t=t.split('[PREENCHER]').join(callData.numero);if(atendimento)t=t.split('[MUNICÍPIO/UF]').join(atendimento).split('[MUNICIPIO/UF]').join(atendimento);if(callData.dataProjeto)t=t.split('____ de __________________ de ______').join(callData.dataProjeto);return t;};
 const resolveDeclaration=(cell:string)=>resolveText(declarationText(wb,cell,coop));
 const declaracaoPropria=resolveDeclaration('A4');
 const declaracaoLimite=resolveDeclaration('A14');
 if(!callData.numero)warnings.push('Número da Chamada Pública não informado na aba DADOS DA CHAMADA.');
 if(!callData.municipio)warnings.push('Município de atendimento não informado na aba DADOS DA CHAMADA.');

 docChildren.push(new Paragraph({children:[new PageBreak()]}));
 docChildren.push(new Paragraph({text:'8. DECLARAÇÃO DE PRODUÇÃO PRÓPRIA',heading:HeadingLevel.HEADING_1}));
 docChildren.push(p('DECLARAÇÃO DE PRODUÇÃO PRÓPRIA (Grupo Formal)',true));
 docChildren.push(p(declaracaoPropria||'Texto da declaração não localizado na aba DECLARACOES.'));
 docChildren.push(p('Local/data: '+(municipality||'[MUNICÍPIO/UF]')+', '+(callData.dataProjeto||'____ de __________________ de ______')+'.'));
 // A7 omitida para evitar repetir local/data já gerado.
 docChildren.push(p(str(val(wb,'DECLARACOES','A9'))));
 docChildren.push(p(str(val(wb,'DECLARACOES','A10'))));
 docChildren.push(new Paragraph({children:[new PageBreak()]}));
 docChildren.push(new Paragraph({text:'9. DECLARAÇÃO DE CONTROLE DO LIMITE INDIVIDUAL',heading:HeadingLevel.HEADING_1}));
 docChildren.push(p(declaracaoLimite||'Texto da declaração não localizado na aba DECLARACOES.'));
 docChildren.push(p('Local/data: '+(municipality||'[MUNICÍPIO/UF]')+', '+(callData.dataProjeto||'____ de __________________ de ______')+'.'));
 // A17 omitida para evitar repetir local/data já gerado.
 docChildren.push(p(str(val(wb,'DECLARACOES','A19'))));
 docChildren.push(p(str(val(wb,'DECLARACOES','A20'))));
 docChildren.push(new Paragraph({children:[new PageBreak()]}));docChildren.push(new Paragraph({text:'CONFERÊNCIA INTERNA – REVISAR ANTES DE PROTOCOLAR',heading:HeadingLevel.HEADING_1}));docChildren.push(p('Esta página é de conferência interna. Não substitui a análise do edital nem a validação documental. O sistema não corrige os valores automaticamente.'));
 docChildren.push(table(['Agricultor(a)','Crédito informado','Total lançado','Saldo (crédito − lançado)','Situação'],[...byFarmer.entries()].map(([key,items])=>{const f=farmers.get(key)||{},v=items.reduce((a,e)=>a+e.total,0),c=f.credito;return[f.nome||items[0].farmer,c===null||c===undefined||Number.isNaN(c)?'Não informado':money(c),money(v),c===null||c===undefined||Number.isNaN(c)?'—':money(c-v),c===null||c===undefined||Number.isNaN(c)?'CRÉDITO AUSENTE':v>c+0.01?'ACIMA DO CRÉDITO':v<c-0.01?'ABAIXO DO CRÉDITO':'CONFERE'];})));
 docChildren.push(new Paragraph({text:'ALERTAS E DIVERGÊNCIAS IDENTIFICADAS',heading:HeadingLevel.HEADING_2}));if(warnings.length){for(const w of warnings)docChildren.push(p('• '+w));}else docChildren.push(p('Nenhuma inconsistência estrutural foi identificada nas conferências automáticas.'));
 docChildren.push(p(`Total geral dos lançamentos: ${money(total)}. A conferência das quantidades com a previsão do edital depende do preenchimento da aba BASE DO PROJETO, quando disponível.`));
 const logoCandidates=[path.join(process.cwd(),'public','logo-coopervales.jpg'),path.join(process.cwd(),'gerador-pnae-web','public','logo-coopervales.jpg'),path.join(process.cwd(),'..','gerador-pnae-web','public','logo-coopervales.jpg')];
 const logoPath=logoCandidates.find(p=>existsSync(p));
 if(!logoPath) throw new Error('Logo da COOPERVALES não encontrada nos caminhos de publicação esperados.');
 const logo=await readFile(logoPath);
 const cover:any[]=[
 new Paragraph({alignment:AlignmentType.CENTER,spacing:{before:900,after:260},children:[new ImageRun({data:logo,type:'jpg',transformation:{width:125,height:125}})]}),
 new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:180},children:[new TextRun({text:'COOPERVALES',bold:true,size:34,color:'176B50'})]}),
 new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:900},children:[new TextRun({text:coop.nome,bold:true,size:22})]}),
 new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:180},children:[new TextRun({text:'PROJETO DE VENDA',bold:true,size:34,color:'176B50'})]}),
 new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:120},children:[new TextRun({text:'ALIMENTOS DA AGRICULTURA FAMILIAR PARA O PNAE',bold:true,size:24})]}),
 new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:500},children:[new TextRun({text:'GRUPO FORMAL',bold:true,size:22})]}),
 new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:180},children:[new TextRun({text:'CHAMADA PÚBLICA Nº '+(callData.numero||'Não informado'),bold:true,size:22})]}),
 new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:120},children:[new TextRun({text:'Entidade executora: '+(callData.entidade||'Não informada'),size:20})]}),
 new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:120},children:[new TextRun({text:'CNPJ: '+(callData.cnpjEntidade||'Não informado'),size:20})]}),
 new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:120},children:[new TextRun({text:'Município: '+(municipality||'Não informado'),size:20})]}),
 new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:120},children:[new TextRun({text:'Data da chamada: '+(callData.data||'Não informada'),size:20})]}),
 new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:120},children:[new TextRun({text:'Local de entrega: '+(callData.localEntrega||'Não informado'),size:20})]}),
 new Paragraph({children:[new PageBreak()]})
 ];
 docChildren.unshift(...cover);
 const brandHeader=new Header({children:[new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:60},children:[new ImageRun({data:logo,type:'jpg',transformation:{width:58,height:58}}),new TextRun({text:'  COOPERVALES',bold:true,size:20,color:'176B50'})]}),new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:100},children:[new TextRun({text:'COOPERATIVA DE AGRICULTURA FAMILIAR E ECONOMIA SOLIDÁRIA DOS VALES MATO-GROSSENSES',size:15,bold:true,color:'333333'})]}),new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:100},children:[new TextRun({text:`CNPJ: ${coop.cnpj}`,size:15,bold:true,color:'333333'})]})]});
 const doc=new Document({styles:{default:{document:{run:{font:'Arial',size:22,color:'222222'},paragraph:{spacing:{after:100}}},heading1:{run:{font:'Arial',size:24,bold:true,color:'176B50'},paragraph:{spacing:{before:180,after:100}}},heading2:{run:{font:'Arial',size:22,bold:true,color:'176B50'}}}},sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:900,right:720,bottom:720,left:720}}},headers:{default:brandHeader},children:docChildren}]});const out=await Packer.toBuffer(doc);
 return new NextResponse(new Uint8Array(out),{headers:{'Content-Type':'application/vnd.openxmlformats-officedocument.wordprocessingml.document','Content-Disposition':'attachment; filename="Projeto_PNAE_COOPERVALES.docx"','Cache-Control':'no-store'}});
 }catch(err:any){console.error(err);return NextResponse.json({error:'Não foi possível processar a planilha. Confira se ela é o modelo PNAE da cooperativa. Detalhe: '+(err?.message||'erro desconhecido')},{status:500});}}
