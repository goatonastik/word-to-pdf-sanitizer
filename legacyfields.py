"""Freeze cached fields in TEMP Word 97-2003 files without rewriting text.

MS-CFB allocation and MS-DOC FibRgFcLcb97/Plcfld/grffldEnd are used to
change only fLocked (bit 4) of existing field-end records. No COM open/save,
stream reconstruction, field evaluation, or result/format changes occur.
Unsupported or ambiguous binary structures fail closed.
"""
import os
import re
import stat
import struct
from fileops import native_path

SIGNATURE=bytes.fromhex('d0cf11e0a1b11ae1')
END=0xfffffffe
FREE=0xffffffff
DYNAMIC={21:'CREATEDATE',22:'SAVEDATE',23:'PRINTDATE',30:'TEMPLATE',31:'DATE',
         32:'TIME',60:'USERNAME',61:'USERINITIALS',62:'USERADDRESS',69:'FILESIZE'}


def require(condition,message='Malformed legacy Word field storage'):
    if not condition:raise ValueError(message+'; PDF withheld and original retained.')


def u16(data,offset):
    require(0<=offset<=len(data)-2)
    return struct.unpack_from('<H',data,offset)[0]


def u32(data,offset):
    require(0<=offset<=len(data)-4)
    return struct.unpack_from('<I',data,offset)[0]


class Stream:
    def __init__(self,raw,blocks,block_size,size):
        require(size<=len(blocks)*block_size)
        self.blocks=blocks;self.block_size=block_size;self.size=size
        self.data=b''.join(raw[p:p+block_size] for p in blocks)[:size]

    def physical(self,offset):
        require(0<=offset<self.size)
        return self.blocks[offset//self.block_size]+offset%self.block_size


class Compound:
    """Strict, read-only allocation reader; exposes offsets for fixed-byte edits."""
    def __init__(self,raw):
        require(len(raw)>=512 and raw[:8]==SIGNATURE)
        require(u16(raw,28)==0xfffe and u16(raw,32)==6)
        major=u16(raw,26);shift=u16(raw,30)
        require((major,shift) in ((3,9),(4,12)))
        size=1<<shift;count=len(raw)//size-1
        require(len(raw)%size==0 and u32(raw,56)==4096)
        def sector(sid):
            require(sid<count)
            return (sid+1)*size
        def words(sid):return struct.unpack_from('<'+str(size//4)+'I',raw,sector(sid))
        fat_ids=[x for x in struct.unpack_from('<109I',raw,76) if x!=FREE]
        difat=[];sid=u32(raw,68)
        for _ in range(u32(raw,72)):
            require(sid not in difat);difat.append(sid)
            row=words(sid);fat_ids.extend(x for x in row[:-1] if x!=FREE);sid=row[-1]
        require(sid in (END,FREE) and len(fat_ids)==u32(raw,44))
        require(len(set(fat_ids+difat))==len(fat_ids)+len(difat))
        fat=[x for sid in fat_ids for x in words(sid)]
        require(len(fat)>=count)
        require(all(sid<count and fat[sid]==0xfffffffd for sid in fat_ids))
        require(all(sid<count and fat[sid]==0xfffffffc for sid in difat))
        owners=set(fat_ids+difat)
        def chain(first,table,limit):
            result=[];seen=set();sid=first
            while sid!=END:
                require(sid<limit and sid<len(table) and sid not in seen)
                seen.add(sid);result.append(sid);sid=table[sid]
            return result
        def regular(first,length=None):
            ids=chain(first,fat,count)
            require(not owners.intersection(ids),'Overlapping legacy Word storage')
            owners.update(ids)
            if length is not None:require(len(ids)==(length+size-1)//size)
            return [sector(sid) for sid in ids]
        directory_blocks=regular(u32(raw,48))
        directory=b''.join(raw[p:p+size] for p in directory_blocks)
        require(len(directory)>=128 and directory[66]==5)
        entries=[]
        for pos in range(0,len(directory),128):
            row=directory[pos:pos+128];kind=row[66]
            if kind==0:entries.append(None);continue
            require(kind in (1,2,5))
            n=u16(row,64);require(2<=n<=64 and n%2==0 and row[n-2:n]==b'\0\0')
            name=row[:n-2].decode('utf-16le')
            length=struct.unpack_from('<Q',row,120)[0]
            require(major==4 or length<=0xffffffff)
            entries.append(dict(name=name,kind=kind,left=u32(row,68),right=u32(row,72),
                                child=u32(row,76),first=u32(row,116),size=length))
        root=entries[0]
        mini_blocks=regular(root['first'],root['size'])
        mini_fat_blocks=regular(u32(raw,60),u32(raw,64)*size)
        mini_fat_bytes=b''.join(raw[p:p+size] for p in mini_fat_blocks)
        mini_fat=struct.unpack('<'+str(len(mini_fat_bytes)//4)+'I',mini_fat_bytes)
        mini_owned=set();streams={};seen=set();names=set()
        def walk(index,prefix):
            if index==FREE:return
            require(index<len(entries) and index not in seen)
            seen.add(index);entry=entries[index];require(entry is not None)
            walk(entry['left'],prefix)
            name=prefix+entry['name'];require(name.casefold() not in names)
            names.add(name.casefold())
            if entry['kind']==2:
                length=entry['size']
                if length<4096:
                    ids=chain(entry['first'],mini_fat,root['size']//64)
                    require(len(ids)==(length+63)//64 and not mini_owned.intersection(ids))
                    mini_owned.update(ids)
                    blocks=[mini_blocks[(sid*64)//size]+(sid*64)%size for sid in ids]
                    streams[name]=Stream(raw,blocks,64,length)
                else:streams[name]=Stream(raw,regular(entry['first'],length),size,length)
            else:
                require(entry['kind']==1);walk(entry['child'],name+'/')
            walk(entry['right'],prefix)
        walk(root['child'],'')
        # Unreachable live entries make alias/signature inspection ambiguous.
        require(all(e is None or i==0 or i in seen for i,e in enumerate(entries)))
        self.streams=streams


def field_plan(raw):
    compound=Compound(raw);streams=compound.streams
    require('WordDocument' in streams,'No supported legacy Word document stream')
    word=streams['WordDocument'].data
    require(u16(word,0)==0xa5ec and u16(word,2) in (0xc1,0xd9,0x101,0x10c,0x112),
            'Unsupported legacy Word version')
    flags=u16(word,10)
    require(not flags & 0x8100,'Encrypted legacy Word fields cannot be inspected')
    require(u16(word,32)==14 and u16(word,62)==22)
    table=streams.get('1Table' if flags & 0x200 else '0Table');require(table is not None)
    counts=[u32(word,64+4*i) for i in (3,4,5,6,7,8,9,10)]
    require(counts[3]==0 and all(n<0x7fffffff for n in counts))
    npairs=u16(word,152);require(npairs>=93 and 154+8*npairs<=len(word))
    def pair(index):
        offset=u32(word,154+8*index);length=u32(word,158+8*index)
        require(not length or offset+length<=len(table.data))
        return offset,table.data[offset:offset+length] if length else b''
    # Piece-table decoding is used to validate field characters and cached results.
    _,clx=pair(33);pos=0
    while pos<len(clx) and clx[pos]==1:
        pos+=3+u16(clx,pos+1)
    require(pos+5<=len(clx) and clx[pos]==2)
    length=u32(clx,pos+1);pcd=clx[pos+5:pos+5+length]
    require(len(pcd)==length and length>=4 and (length-4)%12==0)
    n=(length-4)//12;cps=[u32(pcd,4*i) for i in range(n+1)]
    require(cps[0]==0 and all(a<b for a,b in zip(cps,cps[1:])))
    require(cps[-1]>=sum(counts))
    pieces=[]
    for i in range(n):
        fc=u32(pcd,4*(n+1)+8*i+2);require(not fc & 0x80000000)
        compressed=bool(fc & 0x40000000);offset=fc & 0x3fffffff
        if compressed:require(offset%2==0);offset//=2
        width=1 if compressed else 2
        require(offset+width*(cps[i+1]-cps[i])<=len(word))
        pieces.append((cps[i],cps[i+1],offset,width))
    def text(start,end):
        require(0<=start<=end<=cps[-1]);result=[];covered=0
        for a,b,offset,width in pieces:
            low=max(a,start);high=min(b,end)
            if low>=high:continue
            data=word[offset+(low-a)*width:offset+(high-a)*width];covered+=high-low
            # MS-DOC compressed text is Unicode U+0000..00FF with the Windows
            # punctuation substitutions; field names and delimiters are ASCII.
            if width==2:result.append(data.decode('utf-16le',errors='surrogatepass'))
            else:
                result.append(''.join(bytes([c]).decode('cp1252') if c in
                    (0x80,0x82,0x83,0x84,0x85,0x86,0x87,0x88,0x89,0x8a,0x8b,0x8c,0x8e,0x91,0x92,0x93,0x94,0x95,0x96,0x97,0x98,0x99,0x9a,0x9b,0x9c,0x9e,0x9f)
                    else chr(c) for c in data))
        require(covered==end-start)
        return ''.join(result)
    changes={};fields=[];base=0
    # Main, footnotes, headers, comments, endnotes, body/header text boxes.
    for count,index in zip(counts,(16,18,17,None,19,48,57,59)):
        if index is None:continue
        offset,plc=pair(index);stack=[]
        if plc:
            require(len(plc)>=4 and (len(plc)-4)%6==0)
            n=(len(plc)-4)//6;positions=[u32(plc,4*i) for i in range(n+1)]
            require(all(a<b for a,b in zip(positions,positions[1:])))
            for i,cp in enumerate(positions[:-1]):
                require(cp<count)
                rec=4*(n+1)+2*i;ch=plc[rec]&0x1f;value=plc[rec+1]
                require(ch in (19,20,21) and text(base+cp,base+cp+1)==chr(ch))
                if ch==19:stack.append(dict(start=cp,type=value,sep=None,nested=False))
                elif ch==20:
                    require(stack and stack[-1]['sep'] is None);stack[-1]['sep']=cp
                else:
                    require(bool(stack));field=stack.pop()
                    if stack:stack[-1]['nested']=True
                    if field['type'] not in DYNAMIC:continue
                    name=DYNAMIC[field['type']];sep=field['sep']
                    require(sep is not None and sep+1<cp and value & 0x80,
                            'A dynamic '+name+' field has no saved display value')
                    code=text(base+field['start']+1,base+sep)
                    match=re.match(r'\s*([A-Za-z]+)\b',code)
                    require(match and match[1].upper()==name and not field['nested'],
                            'Ambiguous legacy dynamic field')
                    saved=text(base+sep+1,base+cp)
                    require(not any(c in saved for c in '\x13\x14\x15'),
                            'Nested legacy dynamic field result cannot be frozen safely')
                    physical=table.physical(offset+rec+1)
                    if not value & 0x10:changes[physical]=(value,value|0x10)
                    fields.append(dict(type=name,result=saved,locked=bool(value&0x10)))
            require(not stack)
        base+=count
    if changes:
        require(not any('signature' in name.lower() for name in streams),
                'Signed legacy Word fields cannot be frozen')
    return changes,fields


def freeze_legacy_fields(path):
    with open(native_path(path),'rb') as source:raw=source.read()
    if not raw.startswith(SIGNATURE):
        return dict(fieldCacheInspection='Non-binary legacy input; dynamic fields must already be locked')
    changes,fields=field_plan(raw)
    if changes:
        # In-place writes are restricted to the disposable, hashed working copy.
        # The complete resulting byte sequence must equal the planned flag edits.
        expected=bytearray(raw)
        for offset,(before,after) in changes.items():
            require(raw[offset]==before);expected[offset]=after
        mode=os.stat(native_path(path)).st_mode
        if os.name=='nt' and not mode & stat.S_IWRITE:os.chmod(native_path(path),mode|stat.S_IWRITE)
        with open(native_path(path),'r+b') as target:
            require(target.read()==raw,'Legacy working copy changed during field inspection')
            for offset,(_,after) in changes.items():target.seek(offset);target.write(bytes([after]))
            target.flush();os.fsync(target.fileno());target.seek(0)
            require(target.read()==expected,'Legacy field lock byte verification failed')
        after_changes,after_fields=field_plan(expected)
        require(not after_changes and [(f['type'],f['result']) for f in fields]==
                [(f['type'],f['result']) for f in after_fields], 'Legacy cached field verification failed')
    return dict(dynamicFieldsLocked=len(changes),dynamicFieldTypes='; '.join(sorted({f['type'] for f in fields})),
                fieldCacheInspection='Legacy field lock bytes and saved results verified')
