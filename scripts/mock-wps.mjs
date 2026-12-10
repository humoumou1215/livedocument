export function mockWps(initial, active=initial[0]) {
  const handlers=new Map();
  const host={
    ApiEvent:{
      AddApiEventListener(name,callback){handlers.set(name,callback);},
      RemoveApiEventListener(name){handlers.delete(name);}
    },
    get Workbooks(){return {Count:books.length,Item:i=>({...books[i-1]})};},
    get ActiveWorkbook(){return active?{...active}:null;},
    Selection:{Address:()=>'$B$2'},
  };
  let books=initial;
  return {host, setBooks(next){books=next;}, setActive(book){active=book;},
    emit(name,book,...args){handlers.get(name)?.(book && {...book},...args);}};
}
