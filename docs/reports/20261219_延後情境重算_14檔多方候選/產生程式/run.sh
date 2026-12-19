cd /home/user/company-models
export PATH="$PWD/tools/textdb/bin:$PATH"
for f in innolight kioxia foxconn eoptolink quanta wistron nanya_pcb auras wiwynn gce victory_giant kinsus smci wpg; do
  python3 tools/coord/scen_run.py $f 0.75139,1,1 /tmp/scen/delay/$f.json /tmp/work_scen/d_$f 2>&1 | tail -3
  python3 tools/coord/scen_run.py $f 0.75139,0.75139,0.75139 /tmp/scen/persist/$f.json /tmp/work_scen/p_$f 2>&1 | tail -3
done
echo DONE
