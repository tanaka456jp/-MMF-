"""Synthetic source-contract oracle, not CLR or WPF execution."""
from decimal import Decimal, InvalidOperation, localcontext, ROUND_HALF_EVEN
from pathlib import Path
import re,itertools,json
base=Path(__file__).resolve().parent
source=(base/'new/desktop/Mmf.App/Program.cs').read_text();old=(base/'old/desktop/Mmf.App/Program.cs').read_text();helper=(base/'new/desktop/Mmf.Core/AcceptancePresentation.cs').read_text()
assert old.count('NumberStyles.Number,System.Globalization.CultureInfo.InvariantCulture,out var')==7
assert old.count('decimal.TryParse(rate.Text,System.Globalization.NumberStyles.AllowDecimalPoint')==1
assert source.count('AcceptancePresentation.TryParseUiDecimal(')==8 and 'decimal.TryParse(' not in source
assert 'ParseExact(trimmed)' in helper and 'if(trimmed.Length>67)return false' in helper
MAX=79228162514264337593543950335

def exact(s,group=True):
 original=s; s=s.strip()
 if not group and (original!=s or s.startswith(("+","-"))):return None
 if len(s)>67:return None
 if ',' in s:
  if not group or not re.fullmatch(r'[+-]?[0-9]{1,3}(?:,[0-9]{3})+(?:\.[0-9]+)?',s):return None
  s=s.replace(',','')
 if len(s)>50 or not re.fullmatch(r'[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)',s):return None
 n=Decimal(s); sign, ds, exp=n.as_tuple(); ds=list(ds)
 while ds and ds[-1]==0 and exp<0:ds.pop();exp+=1
 if not ds:return Decimal(0)
 coefficient=int(''.join(map(str,ds)))
 if exp>0:coefficient*=10**exp;exp=0
 if exp< -28 or coefficient>MAX:return None
 return n
# independent integer representation of canonical base-10 value
cases=0;accepted=0;rejected=0;inexact=0
for whole,fraction,sign,group in itertools.product(['0','1','0001','999','1,234','1,2','12,34','1,,000','79,228,162,514,264,337,593,543,950,335','79228162514264337593543950336'],['','.', '.00','.1','.1234567890123456789012345678','.12345678901234567890123456789','.00000000000000000000000000001','.0000000000000000000000000001','.,1'],['','+','-'],[True,False]):
 s=sign+whole+fraction;v=exact(s,group);cases+=1
 if v is None:rejected+=1
 else:accepted+=1;assert Decimal(s.replace(',',''))==v
assert exact('1.00000000000000000000000000001') is None
assert exact('0.00000000000000000000000000001') is None
assert exact('1,234.56')==Decimal('1234.56')
assert exact('1,234.56',False) is None
assert exact('+150',False) is None and exact(' 150',False) is None
for n in ['1.00000000000000000000000000001','0.00000000000000000000000000001']:
 with localcontext() as c:c.prec=80;v=Decimal(n);rounded=v.quantize(Decimal('1e-28'),rounding=ROUND_HALF_EVEN)
 assert rounded in [Decimal(0),Decimal(1)] and rounded!=v
print(json.dumps({'source_sites':8,'synthetic_contract_cases':cases,'accepted':accepted,'rejected':rejected,'legacy_decimal_rounding_examples_model':2,'actual_CLR':'NOT_RUN','actual_WPF':'NOT_RUN'},indent=2))
