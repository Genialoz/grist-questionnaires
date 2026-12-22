// Organisation visuelle uniquement : aucune modification des données Grist.
const code=value=>String(value??"").trim();
export function subfichePlacement(children=[],visibleQuestions=[]){
  const start=[],after=new Map(),end=[];
  const visible=new Set(visibleQuestions.map(q=>code(q.Question_Code)).filter(Boolean));
  for(const type of children){
    const position=code(type.positionAfterQuestion);
    if(position==="__debut__")start.push(type);
    else if(position&&visible.has(position)){
      if(!after.has(position))after.set(position,[]);
      after.get(position).push(type);
    }else end.push(type);
  }
  return {start,after,end};
}
