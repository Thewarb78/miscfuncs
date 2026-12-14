echo "=== Extra jars ==="
JARS=/opt/spark/jars
for pattern in "aws-java-sdk-bundle-*.jar" "hadoop-aws-*.jar" "spark-avro_*.jar" "hadoop-client-api-*.jar"; do
  matches=$(ls ${JARS}/${pattern} 2>/dev/null)
  if [ -z "$matches" ]; then
    echo "MISSING: ${pattern}"
    exit 1
  fi
  for f in $matches; do
    echo "  $(basename "$f")  ($(du -h "$f" | cut -f1))"
  done
done

echo "=== Hadoop version match ==="
ha=$(ls ${JARS}/hadoop-aws-*.jar | sed -E 's/.*hadoop-aws-(.*)\.jar/\1/')
hc=$(ls ${JARS}/hadoop-client-api-*.jar | sed -E 's/.*hadoop-client-api-(.*)\.jar/\1/')
echo "  hadoop-aws: ${ha}  bundled hadoop: ${hc}"
if [ "$ha" != "$hc" ]; then
  echo "hadoop-aws does not match bundled Hadoop"
  exit 1
fi