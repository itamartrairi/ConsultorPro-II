# NFS-e por atendimento

No Consultor Pro, o titular encontra **Nota Fiscal** depois de **Relatórios**. Um consultor trabalhando no espaço de outra credenciada não pode transmitir pela credenciada.

## Anexar ou substituir o A1

Em **Nota Fiscal → Configuração fiscal**, salve o CNPJ do prestador nos padrões. Em **Certificado digital A1**, escolha o arquivo .pfx ou .p12 (até 256 KB), informe a senha e clique em **Validar certificado**. A verificação local confere a leitura da chave RSA, o CNPJ no nome do titular e as datas. A aceitação pela autoridade fiscal ainda precisa ser testada. Clique em **Limpar seleção** para descartar os dados locais.

O botão **Salvar certificado** ou **Substituir certificado** requer a função de produção do Netlify com Firebase Admin e NFSE_MASTER_KEY, login verificado e CNPJ correspondente. A vinculação exige confirmação. A senha e o arquivo são enviados por HTTPS somente nessa etapa. Apenas o par de chaves e certificado criptografado e os dados de controle ficam armazenados. A substituição para a mesma empresa reinicia a homologação. Não compartilhe senha ou arquivo no chat.

## Operação

1. Em **Configuração fiscal**, informe os dados da empresa, IBGE do prestador, série de DPS exclusiva e ainda sem uso, serviço, NBS, alíquota e preço por hora. Confirme o enquadramento com a contabilidade.
2. Em **Nova nota**, escolha um atendimento sincronizado. O sistema soma as horas concluídas reconhecidas em formato decimal. Confira as horas faturáveis e o valor. Se mudar o valor por hora ou as horas, clique em **Calcular por hora**. É possível informar valor fechado.
3. Escolha o tomador, que pode ser diferente do beneficiário. O atalho Sebrae é específico da unidade de Itapipoca. Confira o código IBGE, que determina a localidade transmitida, a competência, a OS, o SGF, a ajuda de custo e o vencimento interno. A revisão opcional com IA envia a descrição ao provedor de IA do Consultor Pro. Revise o texto antes de confirmar.
4. Confira se já houve cobrança por outro sistema ou em lote. Há um bloqueio por atendimento, titular e ambiente. O histórico não importa notas externas.
5. Revise o ambiente e confirme. Em caso de falha, consulte **Histórico e recebimentos**. Uma DPS pendente deve ser consultada, sem repetir o envio. Se continuar pendente, verifique a DPS no portal e com o suporte fiscal antes de intervir. Uma rejeição explícita permite correção.
6. As notas de produção autorizadas aparecem em **Histórico e recebimentos** com vencimento, saldo e baixa integral. Baixe o XML por ali. Para o DANFSe, entre no Emissor Nacional com a mesma empresa e abra o link de PDF. Se a sessão expirar, acesse Notas emitidas e procure pela chave.

## Configuração administrativa

Esta versão atende ao caso de ME/EPP com tributos federais e ISS pelo Simples, sem retenções, benefícios, deduções, regime especial, intermediário ou destaque de IBS/CBS. Usa DPS 1.01 até dezembro de 2026. Outros casos exigem adequação do leiaute. Não inclui cancelamento, substituição ou importação retroativa. Cada conta tem um emitente por vez.

- Use Netlify Functions em /api/nfse. A função requer FIREBASE_SERVICE_ACCOUNT_JSON com acesso ao banco do app. Verifique o banco nomeado e publique as regras que negam acesso direto às coleções nfseVault, nfseContas e nfseSeries, inclusive subcoleções. O repositório já usa lista explícita de coleções permitidas.
- Gere uma chave aleatória de 32 bytes em base64, por exemplo com openssl rand -base64 32. Guarde em cofre e configure NFSE_MASTER_KEY exclusivamente no servidor de produção e na estação administrativa protegida. Separe projetos de prévia e produção. Não use prefixo VITE. Não envie certificado, senha, token ou chave pelo chat, pelo Git ou em arquivos públicos.
- Como alternativa ao envio pelo sistema, na estação administrativa autorizada, use o mesmo Firebase e chave mestra. Valide a identidade do titular e a autorização de uso do certificado. Injete NFSE_OWNER_EMAIL e NFSE_A1_PASSWORD temporariamente pelo gerenciador de segredos. Com o A1 fora do repositório, execute o comando abaixo com o UID da configuração fiscal e CNPJ sem máscara. O script exige certificado RSA vigente com CN terminado em dois-pontos seguido pelo CNPJ. A senha não é armazenada. A chave privada fica criptografada com AES-256-GCM e vinculada ao UID e CNPJ. Remova as variáveis temporárias após o uso.

```sh
node --import tsx scripts/nfse-a1.ts "$UID_TITULAR" "$CNPJ" "$CAMINHO_PFX"
```

- A instalação ou troca de certificado reinicia a homologação. Faça uma emissão de teste com dados de teste autorizados em produção restrita, confira o XML e teste a consulta. O retorno de homologação registra a impressão digital do certificado. Somente depois da aprovação do titular, habilite production como booleano true em nfseVault/{uid} via administração segura e NFSE_PRODUCTION=1 no ambiente production do Netlify. Para desativar, remova a liberação. Não altere a sequência em nfseSeries sem conciliação.
- Teste local sem transmissão com node --import tsx test/nfse.test.ts. O teste usa chaves efêmeras. A validação local não garante aceite pela Sefin. No validador libxml2, o padrão da série no XSD 1.01 inclui âncoras interpretadas como literais. A série é validada separadamente com cinco dígitos e faixa limitada. Confirme em homologação antes de liberar o ambiente real.

[Documentação e esquemas oficiais](https://www.gov.br/nfse/pt-br/biblioteca/documentacao-tecnica/documentacao-atual/) · [Ambientes da API](https://www.gov.br/nfse/pt-br/biblioteca/documentacao-tecnica/apis-prod-restrita-e-producao)
